//! `word/numbering.xml` parsing, multi-level list marker calculation (including Korean formats),
//! and surgical `<w:numPr>` / `numbering.xml` splicing (`SetParagraphList`).

use crate::edit::{canonical, invalid, scan, splice, splice_ppr_tracked, Batch};
use crate::reader::{attr, next, related_part, xml_err, xml_reader, Ns};
use crate::types::{BodyBlock, DocxError, ListKind, ListMarker, ListSpec};
use bitefoundry_opc::OpcPackage;
use quick_xml::events::Event;
use std::collections::HashMap;

const WML: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const NUMBERING_REL: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering";
const NUMBERING_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml";
const BULLETS: [&str; 3] = ["•", "◦", "▪"];
const GANADA: &str = "가나다라마바사아자차카타파하";
const CHOSUNG: &str = "ㄱㄴㄷㄹㅁㅂㅅㅇㅈㅊㅋㅌㅍㅎ";
const KOREAN_DIGITS: [&str; 10] = ["영", "일", "이", "삼", "사", "오", "육", "칠", "팔", "구"];

/// One `<w:lvl>`: its first counter value, format, marker text and paragraph indents.
#[derive(Debug, Clone, Default)]
struct Level {
    start: i32,
    fmt: String,
    text: String,
    left_twips: Option<i32>,
    hanging_twips: Option<i32>,
    first_line_twips: Option<i32>,
}

#[derive(Debug, Clone, Default)]
struct AbstractNum {
    style_link: Option<String>,
    num_style_link: Option<String>,
    levels: HashMap<u8, Level>,
}

#[derive(Debug, Clone, Default)]
struct Num {
    abstract_id: i32,
    /// per `ilvl`: `<w:startOverride>` and the inline `<w:lvl>` of a `<w:lvlOverride>`
    overrides: HashMap<u8, (Option<i32>, Option<Level>)>,
}

/// Parsed list definitions from `word/numbering.xml`.
#[derive(Debug, Clone, Default)]
pub struct NumberingTable {
    abstracts: HashMap<i32, AbstractNum>,
    nums: HashMap<i32, Num>,
}

impl NumberingTable {
    /// The level `ilvl` of list instance `num_id`, with overrides and style links applied.
    fn level(&self, num_id: i32, ilvl: u8) -> Option<Level> {
        let num = self.nums.get(&num_id)?;
        let over = num.overrides.get(&ilvl);
        let mut level = match over.and_then(|o| o.1.clone()) {
            Some(level) => level,
            None => {
                let own = self.abstracts.get(&num.abstract_id)?;
                // a numStyleLink definition borrows the levels of the one carrying that styleLink
                let linked = own.num_style_link.as_ref().and_then(|style| {
                    let has = |a: &&AbstractNum| a.style_link.as_ref() == Some(style);
                    self.abstracts.values().find(has)
                });
                linked.unwrap_or(own).levels.get(&ilvl)?.clone()
            }
        };
        if let Some(start) = over.and_then(|o| o.0) {
            level.start = start;
        }
        Some(level)
    }

    /// Advances `counters` for a paragraph at `ilvl` and renders its marker.
    fn marker(&self, num_id: i32, ilvl: u8, counters: &mut [Option<i32>; 9]) -> Option<ListMarker> {
        let at = usize::from(ilvl);
        let level = self.level(num_id, ilvl).filter(|_| at < 9)?;
        let start = |k: usize| self.level(num_id, k as u8).map_or(1, |l| l.start);
        for (k, counter) in counters.iter_mut().enumerate().take(at) {
            counter.get_or_insert_with(|| start(k));
        }
        counters[at] = Some(counters[at].map_or(level.start, |n| n.saturating_add(1)));
        counters[at + 1..].fill(None);
        let ordered = level.fmt != "bullet";
        let mut marker = level.text;
        if !ordered {
            marker = BULLETS[at % BULLETS.len()].to_string();
        }
        for (k, counter) in counters.iter().enumerate() {
            let token = format!("%{}", k + 1);
            if ordered && marker.contains(&token) {
                let fmt = self.level(num_id, k as u8).map(|l| l.fmt);
                let n = counter.unwrap_or_else(|| start(k));
                marker = marker.replace(&token, &format_counter(fmt.as_deref().unwrap_or(""), n));
            }
        }
        Some(ListMarker {
            num_id,
            ilvl,
            marker,
            ordered,
            left_twips: level.left_twips,
            hanging_twips: level.hanging_twips,
            first_line_twips: level.first_line_twips,
        })
    }
}

/// The `<w:lvl>` being read: an override's inline one, else the abstract definition's.
fn open_level(
    table: &mut NumberingTable,
    (abs, num, lvl): (Option<i32>, Option<i32>, Option<u8>),
) -> Option<&mut Level> {
    let lvl = lvl?;
    match (num, abs) {
        (Some(n), _) => {
            let slot = table.nums.get_mut(&n)?.overrides.entry(lvl).or_default();
            Some(slot.1.get_or_insert_with(Level::default))
        }
        (None, Some(a)) => Some(table.abstracts.get_mut(&a)?.levels.entry(lvl).or_default()),
        (None, None) => None,
    }
}

/// Parses numbering XML; also returns where the first `<w:num>` starts and where a new `<w:num>`
/// goes (before `<w:numIdMacAtCleanup>` or the root end tag).
fn parse_xml(
    xml: &str,
    part: &str,
) -> Result<(NumberingTable, Option<usize>, Option<usize>), DocxError> {
    let (mut reader, mut table) = (xml_reader(xml), NumberingTable::default());
    let (mut first_num, mut tail) = (None, None);
    let mut ppr_depth = 0;
    let (mut abs, mut num, mut over, mut lvl) = (None::<i32>, None::<i32>, None::<u8>, None::<u8>);
    loop {
        let at = reader.buffer_position() as usize;
        let (ns, event) = next(&mut reader, part)?;
        match &event {
            Event::Start(e) | Event::Empty(e) if ns == Ns::W => {
                let int = |name: &str| attr(e, name).and_then(|v| v.trim().parse::<i32>().ok());
                let ilvl = || attr(e, "ilvl").and_then(|v| v.trim().parse::<u8>().ok());
                let val = || attr(e, "val").unwrap_or_default();
                match e.local_name().as_ref() {
                    "abstractNum" => {
                        abs = int("abstractNumId");
                        if let Some(id) = abs {
                            table.abstracts.entry(id).or_default();
                        }
                    }
                    "num" => {
                        first_num.get_or_insert(at);
                        num = int("numId");
                        if let Some(id) = num {
                            table.nums.entry(id).or_default();
                        }
                    }
                    "numIdMacAtCleanup" => tail = tail.or(Some(at)),
                    "lvlOverride" => over = ilvl(),
                    "lvl" => {
                        lvl = over.or_else(ilvl);
                        open_level(&mut table, (abs, num, lvl));
                    }
                    "ind" if ppr_depth == 1 => {
                        if let Some(level) = open_level(&mut table, (abs, num, lvl)) {
                            level.left_twips = int("left");
                            level.hanging_twips = int("hanging");
                            level.first_line_twips = int("firstLine");
                        }
                    }
                    name => {
                        let (definition, instance) = (
                            abs.and_then(|id| table.abstracts.get_mut(&id)),
                            num.and_then(|id| table.nums.get_mut(&id)),
                        );
                        match (name, definition, instance, over) {
                            ("styleLink", Some(a), ..) => a.style_link = Some(val()),
                            ("numStyleLink", Some(a), ..) => a.num_style_link = Some(val()),
                            ("abstractNumId", _, Some(n), _) => {
                                n.abstract_id = int("val").unwrap_or_default();
                            }
                            ("startOverride", _, Some(n), Some(o)) => {
                                n.overrides.entry(o).or_default().0 = int("val");
                            }
                            ("start" | "numFmt" | "lvlText", ..) => {
                                if let Some(level) = open_level(&mut table, (abs, num, lvl)) {
                                    match name {
                                        "start" => level.start = int("val").unwrap_or_default(),
                                        "numFmt" => level.fmt = val(),
                                        _ => level.text = val(),
                                    }
                                }
                            }
                            _ => {}
                        }
                    }
                }
            }
            Event::End(e) if ns == Ns::W => match e.local_name().as_ref() {
                "abstractNum" => abs = None,
                "num" => num = None,
                "lvlOverride" => over = None,
                "lvl" => lvl = None,
                "numbering" => tail = tail.or(Some(at)),
                _ => {}
            },
            Event::Eof => return Ok((table, first_num, tail)),
            _ => {}
        }
        // Only direct children of the current pPr apply, not the old pPr inside pPrChange.
        match event {
            Event::Start(_) if ppr_depth > 0 => ppr_depth += 1,
            Event::End(_) if ppr_depth > 0 => ppr_depth -= 1,
            Event::Start(e) if ns == Ns::W && e.local_name().as_ref() == "pPr" => ppr_depth = 1,
            _ => {}
        }
    }
}

/// Parses `word/numbering.xml` linked from `main_part`, if present.
pub fn parse_numbering(package: &OpcPackage, main_part: &str) -> Result<NumberingTable, DocxError> {
    let Some(part) = related_part(package, main_part, "/numbering")? else {
        return Ok(NumberingTable::default());
    };
    Ok(parse_xml(&package.read_part_xml_utf8(&part)?, &part)?.0)
}

/// Computes and attaches `ParagraphData.list` markers in document order across body and table cells.
pub fn compute_list_markers(
    blocks: &mut [BodyBlock],
    table: &NumberingTable,
    raw_num_prs: &HashMap<String, (i32, u8)>,
) {
    fn walk(
        blocks: &mut [BodyBlock],
        table: &NumberingTable,
        raw: &HashMap<String, (i32, u8)>,
        counters: &mut HashMap<i32, [Option<i32>; 9]>,
    ) {
        for block in blocks {
            match block {
                BodyBlock::Paragraph(p) => {
                    p.list = raw.get(&p.path).and_then(|&(num_id, ilvl)| {
                        table.marker(num_id, ilvl, counters.entry(num_id).or_default())
                    });
                }
                BodyBlock::Table(t) => {
                    let cells = t.rows.iter_mut().flat_map(|r| r.cells.iter_mut());
                    cells.for_each(|c| walk(&mut c.blocks, table, raw, counters));
                }
            }
        }
    }
    walk(blocks, table, raw_num_prs, &mut HashMap::new());
}

/// The `n`th symbol of `set`, doubled, tripled, ... on each further pass (`a..z, aa, bb, ..`).
fn cycled(set: &str, n: i32) -> String {
    let symbols: Vec<char> = set.chars().collect();
    let i = (n - 1) as usize;
    std::iter::repeat_n(symbols[i % symbols.len()], i / symbols.len() + 1).collect()
}

fn roman(mut n: i32) -> String {
    const PARTS: [(i32, &str); 13] = [
        (1000, "M"),
        (900, "CM"),
        (500, "D"),
        (400, "CD"),
        (100, "C"),
        (90, "XC"),
        (50, "L"),
        (40, "XL"),
        (10, "X"),
        (9, "IX"),
        (5, "V"),
        (4, "IV"),
        (1, "I"),
    ];
    let mut out = String::new();
    for (value, text) in PARTS {
        while n >= value {
            out.push_str(text);
            n -= value;
        }
    }
    out
}

/// Sino-Korean reading of `1..=9999` (`십일`, `이십`, `백이십삼`).
fn korean_counting(n: i32) -> String {
    let mut out = String::new();
    for (unit, name) in [(1000, "천"), (100, "백"), (10, "십"), (1, "")] {
        let digit = (n / unit % 10) as usize;
        if digit > 1 || (digit == 1 && unit == 1) {
            out.push_str(KOREAN_DIGITS[digit]);
        }
        if digit > 0 {
            out.push_str(name);
        }
    }
    out
}

/// Formats one list counter value according to OOXML `w:numFmt` (including Korean formats).
/// Values a format has no symbol for (zero, negatives, very large numbers) come out as decimal.
pub fn format_counter(fmt: &str, n: i32) -> String {
    let decimal = n.to_string();
    match fmt {
        "bullet" => "•".to_string(),
        "decimalZero" => format!("{n:02}"),
        "lowerLetter" if (1..=780).contains(&n) => cycled("abcdefghijklmnopqrstuvwxyz", n),
        "upperLetter" if (1..=780).contains(&n) => cycled("ABCDEFGHIJKLMNOPQRSTUVWXYZ", n),
        "lowerRoman" if (1..=3999).contains(&n) => roman(n).to_lowercase(),
        "upperRoman" if (1..=3999).contains(&n) => roman(n),
        "ganada" if (1..=420).contains(&n) => cycled(GANADA, n),
        "chosung" if (1..=420).contains(&n) => cycled(CHOSUNG, n),
        "koreanCounting" if (1..=9999).contains(&n) => korean_counting(n),
        "koreanDigital" if n >= 1 => {
            let digit = |c: char| KOREAN_DIGITS[c as usize - '0' as usize];
            decimal.chars().map(digit).collect()
        }
        "decimalEnclosedCircle" if (1..=20).contains(&n) => {
            char::from_u32(0x2460 + n as u32 - 1).map_or(decimal, String::from)
        }
        "decimalEnclosedCircle" => format!("({n})"),
        _ => decimal,
    }
}

/// One `<w:lvl>` of the built-in `kind` template.
fn level_xml(kind: ListKind, i: usize) -> String {
    let own = format!("%{}.", i + 1);
    let (fmt, text) = match kind {
        ListKind::Bullet => ("bullet", BULLETS[i % BULLETS.len()].to_string()),
        ListKind::Decimal => ("decimal", (1..=i + 1).map(|k| format!("%{k}.")).collect()),
        ListKind::Ganada if i.is_multiple_of(2) => ("ganada", own),
        ListKind::Ganada => ("decimal", format!("%{})", i + 1)),
        ListKind::LowerLetter => ("lowerLetter", own),
        ListKind::UpperLetter => ("upperLetter", own),
        ListKind::LowerRoman => ("lowerRoman", own),
        ListKind::UpperRoman => ("upperRoman", own),
        ListKind::Chosung => ("chosung", own),
        ListKind::KoreanCounting => ("koreanCounting", own),
        ListKind::DecimalEnclosedCircle => ("decimalEnclosedCircle", format!("%{}", i + 1)),
    };
    format!(
        r#"<w:lvl w:ilvl="{i}"><w:start w:val="1"/><w:numFmt w:val="{fmt}"/><w:lvlText w:val="{text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="{}" w:hanging="360"/></w:pPr></w:lvl>"#,
        720 * (i + 1)
    )
}

/// Adds a list instance (`<w:num>`) and returns its `numId`: of a new `kind` definition
/// (`<w:abstractNum>`), or with `of` another instance of the definition that list uses.
/// `restart` is a level of the instance and the number it starts at.
fn new_list(
    batch: &mut Batch<'_>,
    kind: ListKind,
    of: Option<i32>,
    restart: Option<(u8, i32)>,
) -> Result<i32, DocxError> {
    let rels = batch.main_rels()?;
    let part = match rels.iter().find(|r| r.rel_type.ends_with("/numbering")) {
        Some(r) => bitefoundry_opc::resolve_rel_target(batch.main, &r.target)?,
        None => format!("{}numbering.xml", batch.main_dir()),
    };
    let xml = match batch.read_part_pending(&part)? {
        Some(bytes) => {
            let raw = String::from_utf8(bytes).map_err(|e| xml_err(&part, e))?;
            if let Some(end) = raw
                .find("<w:numbering")
                .and_then(|s| raw[s..].find("/>").map(|e| s + e))
                .filter(|_| !raw.contains("</w:numbering>"))
            {
                format!("{}{}</w:numbering>{}", &raw[..end], ">", &raw[end + 2..])
            } else {
                raw
            }
        }
        None => {
            batch.ensure_main_rel(NUMBERING_REL, "numbering.xml", false)?;
            batch.ensure_override(&format!("/{part}"), NUMBERING_TYPE)?;
            format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="{WML}"></w:numbering>"#
            )
        }
    };
    let (table, first_num, tail) = parse_xml(&xml, &part)?;
    let tail = tail.ok_or_else(|| xml_err(&part, "no </w:numbering> end tag"))?;
    let num_id = table.nums.keys().copied().max().unwrap_or(0) + 1;
    let (abstract_id, abstract_num) = match of {
        Some(list) => match table.nums.get(&list) {
            Some(num) => (num.abstract_id, String::new()),
            None => return invalid(format!("list {list} is not in the numbering part")),
        },
        None => {
            let id = table.abstracts.keys().copied().max().unwrap_or(0) + 1;
            let levels: String = (0..9).map(|i| level_xml(kind, i)).collect();
            let definition = format!(
                r#"<w:abstractNum w:abstractNumId="{id}"><w:multiLevelType w:val="multilevel"/>{levels}</w:abstractNum>"#
            );
            (id, definition)
        }
    };
    let restart = restart.map(|(level, start)| {
        format!(
            r#"<w:lvlOverride w:ilvl="{level}"><w:startOverride w:val="{start}"/></w:lvlOverride>"#
        )
    });
    let num = format!(
        r#"<w:num w:numId="{num_id}"><w:abstractNumId w:val="{abstract_id}"/>{}</w:num>"#,
        restart.unwrap_or_default()
    );
    // schema order: every abstractNum, then every num, then numIdMacAtCleanup
    let edits = match first_num {
        Some(at) => vec![(at..at, abstract_num), (tail..tail, num)],
        None => vec![(tail..tail, abstract_num + &num)],
    };
    batch.stage_part(part, splice(&xml, edits).into_bytes());
    Ok(num_id)
}

pub(crate) fn apply_set_list(
    batch: &mut Batch<'_>,
    xml: &str,
    path: &str,
    list: Option<&ListSpec>,
) -> Result<String, DocxError> {
    let path = canonical(path)?;
    let found = scan(xml, &batch.part, batch.root, Some(&path))?;
    let span = found.blocks[found.index(&path)?].span.clone();
    crate::sdt::guard_block_edit(xml, &batch.part, batch.root, &path, &span)?;
    let para = found.para.ok_or(DocxError::TargetNotFound(path))?;
    let num_pr = match list {
        Some(spec) if spec.level > 8 => {
            return Err(DocxError::InvalidEdit(format!(
                "list level {} is past the last level, 8",
                spec.level
            )));
        }
        Some(spec) => {
            // a restart is a new instance of the list's definition, which the group then is
            let restart = spec.start_override.map(|start| (spec.level, start));
            let group = spec.num_id.filter(|id| *id < 0);
            let known = match group {
                Some(group) => batch.list_groups.get(&group).copied(),
                None => spec.num_id.filter(|id| *id > 0),
            };
            let num_id = match known {
                Some(id) if restart.is_none() => id,
                of => new_list(batch, spec.kind, of, restart)?,
            };
            if let Some(group) = group {
                batch.list_groups.insert(group, num_id);
            }
            format!(
                r#"<w:numPr><w:ilvl w:val="{}"/><w:numId w:val="{num_id}"/></w:numPr>"#,
                spec.level
            )
        }
        // numbering that comes from the style can only be switched off, not removed
        None if batch.styles.para_num_pr(para.style.as_deref()).is_some() => {
            r#"<w:numPr><w:numId w:val="0"/></w:numPr>"#.to_string()
        }
        None => String::new(),
    };
    let sets = [("numPr", num_pr)];
    Ok(splice_ppr_tracked(batch, xml, &para, span, &sets))
}
