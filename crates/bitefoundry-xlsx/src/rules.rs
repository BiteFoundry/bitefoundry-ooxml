//! Worksheet conditional formatting and input validation. Rule IDs are sheet-local
//! document positions. Refresh them after inserting, moving or deleting rules.
use crate::coords::{contains, range_text, same, shift_formula};
use crate::reader::{self, xml_err};
use crate::struct_edit::{append_worksheet_child_ordered, splice_container_child, WorkingParts};
use crate::xml_util::{
    self as xml, attr, attribute, prefix, splice, xml_escape_attr, xml_escape_text, Element,
};
use crate::{styles, types::*, XlsxWorkbook};
use std::collections::{BTreeMap, BTreeSet};

type Result<T> = std::result::Result<T, XlsxError>;
type Override = (u32, CellCoord, EditValue);
/// Cells one conditional-format evaluation may test with formula rules.
pub(crate) const MAX_CF_EVAL_CELLS: u64 = 50_000;
pub(crate) fn check_cf_cells(count: u64) -> Result<()> {
    if count > MAX_CF_EVAL_CELLS {
        return Err(XlsxError::UnsupportedStructuralOp(format!(
            "conditional formats would evaluate {count} cells; the limit is {MAX_CF_EVAL_CELLS}"
        )));
    }
    Ok(())
}
fn invalid(s: &str) -> XlsxError {
    xml_err("worksheet", s)
}
fn sheet(wb: &XlsxWorkbook, id: u32) -> Result<&SheetInfo> {
    wb.info
        .sheets
        .iter()
        .find(|s| s.sheet_id == id)
        .ok_or_else(|| XlsxError::SheetNotFound(id.to_string()))
}
fn nodes(x: &str) -> Result<Vec<Element>> {
    let mut ns = xml::namespaced_elements(x)?;
    if !ns.first().is_some_and(|n| {
        n.name == "worksheet" && matches!(n.uri.as_ref(), reader::MAIN | reader::STRICT)
    }) {
        return Err(invalid("missing worksheet"));
    }
    for n in &mut ns {
        match n.uri.as_ref() {
            reader::MAIN | reader::STRICT => (),
            xml::X14 => n.name.insert_str(0, "x14:"),
            xml::XM => n.name.insert_str(0, "xm:"),
            _ => n.name.clear(),
        }
    }
    Ok(ns)
}
fn text(s: &str) -> Result<String> {
    quick_xml::escape::unescape(s)
        .map(|s| s.into_owned())
        .map_err(|e| invalid(&e.to_string()))
}
fn flag(tag: &str, k: &str, default: bool) -> bool {
    attr(tag, k).map_or(default, |s| matches!(s, "true" | "1" | "on"))
}
fn ranges(tag: &str) -> Result<Vec<CellRange>> {
    sqrefs(attr(tag, "sqref").unwrap_or_default())
}
fn sqrefs(escaped: &str) -> Result<Vec<CellRange>> {
    let raw = text(escaped)?;
    let rs = raw
        .split_whitespace()
        .map(|s| CellRange::parse(s).ok_or_else(|| XlsxError::InvalidAddress(s.into())))
        .collect::<Result<Vec<_>>>()?;
    if rs.is_empty() {
        return Err(XlsxError::InvalidAddress(raw));
    }
    Ok(rs)
}
fn sqref(rs: &[CellRange]) -> Result<String> {
    let s = rs
        .iter()
        .copied()
        .map(range_text)
        .collect::<Vec<_>>()
        .join(" ");
    if rs.is_empty() || rs.iter().any(|r| !r.is_valid()) {
        return Err(XlsxError::InvalidAddress(s));
    }
    Ok(s)
}
pub(crate) fn origin(rs: &[CellRange]) -> CellCoord {
    rs.iter()
        .map(|r| r.start)
        .reduce(|a, b| CellRange::new(a, b).start)
        .unwrap_or(CellCoord { row: 1, col: 1 })
}
fn masked(
    wb: &XlsxWorkbook,
    s: &SheetInfo,
    rs: &[CellRange],
    formulas: impl Iterator<Item = String>,
) -> bool {
    let hidden = |s: &SheetInfo, r| {
        let data = &wb.parsed[&s.part_path];
        data.protection.protected
            && data
                .cells_in(r)
                .any(|c| wb.styles.hidden(data.effective_style(c.coord, c.s)))
    };
    if rs.iter().any(|&r| hidden(s, r)) {
        return true;
    }
    let mut mask = false;
    let start = origin(rs);
    // A relative reference may reach a hidden cell anywhere in the applied area.
    for f in formulas {
        crate::coords::references(&f, &s.name, |name, r| {
            for area in rs {
                let mut last = r.end;
                last.row =
                    (last.row.saturating_add(area.end.row - start.row)).min(CellCoord::MAX_ROW);
                last.col =
                    (last.col.saturating_add(area.end.col - start.col)).min(CellCoord::MAX_COL);
                let region = CellRange::new(r.start, last);
                mask |= wb
                    .info
                    .sheets
                    .iter()
                    .any(|s| same(&s.name, name) && hidden(s, region));
            }
        });
    }
    mask
}

macro_rules! tokens {
    ($ty:ident, $($v:ident=$s:literal),+) => {
        impl $ty {
            fn token(self)->&'static str { match self { $(Self::$v=>$s,)+ } }
            fn parse(s:&str)->Option<Self> { match s { $($s=>Some(Self::$v),)+ _=>None } }
        }
    }
}
tokens!(
    CfRuleKind,
    CellIs = "cellIs",
    Expression = "expression",
    DuplicateValues = "duplicateValues",
    UniqueValues = "uniqueValues",
    ColorScale = "colorScale",
    DataBar = "dataBar"
);
tokens!(
    CfValueType,
    Min = "min",
    Max = "max",
    Num = "num",
    Percent = "percent",
    Percentile = "percentile",
    Formula = "formula"
);
tokens!(
    ValidationKind,
    Any = "none",
    Whole = "whole",
    Decimal = "decimal",
    List = "list",
    Date = "date",
    Time = "time",
    TextLength = "textLength",
    Custom = "custom"
);
tokens!(
    ValidationAlert,
    Stop = "stop",
    Warning = "warning",
    Information = "information"
);
macro_rules! operators {
    ($ty:ident) => {
        tokens!(
            $ty,
            Between = "between",
            NotBetween = "notBetween",
            Equal = "equal",
            NotEqual = "notEqual",
            LessThan = "lessThan",
            LessThanOrEqual = "lessThanOrEqual",
            GreaterThan = "greaterThan",
            GreaterThanOrEqual = "greaterThanOrEqual"
        );
    };
}
operators!(CfOperator);
operators!(ValidationOp);

fn entries<'a>(
    ns: &'a [Element],
    group: &'static str,
    child: &'static str,
) -> Vec<(&'a Element, &'a Element)> {
    ns[0]
        .children(ns, group)
        .flat_map(|g| g.children(ns, child).map(move |c| (g, c)))
        .collect()
}
const CF: &str = "conditionalFormatting";
const DV: &str = "dataValidations";

fn color_xml(p: &str, name: &str, c: &StyleColor) -> String {
    let tag = format!("<{p}{name}/>");
    match c {
        StyleColor::Rgb(v) => attrs(tag, &[("rgb", Some(v))]),
        StyleColor::Indexed(i) => attribute(&tag, "indexed", Some(&i.to_string())),
        StyleColor::Auto => attribute(&tag, "auto", Some("1")),
        StyleColor::Theme { theme, tint } => attrs(
            tag,
            &[
                ("theme", Some(&theme.to_string())),
                ("tint", tint.map(|v| v.to_string()).as_deref()),
            ],
        ),
    }
}
fn color(tag: &str) -> Result<StyleColor> {
    use quick_xml::events::Event;
    let mut rd = quick_xml::Reader::from_str(tag);
    if let Ok(Event::Empty(e) | Event::Start(e)) = rd.read_event() {
        if let Some(c) = styles::color("worksheet", &e)? {
            return Ok(c);
        }
    }
    Err(invalid("invalid CF color"))
}

/// Data bar colors are ordered positive fill, optional negative fill, axis.
pub fn conditional_formats(wb: &XlsxWorkbook, sheet_id: u32) -> Result<Vec<ConditionalFormatRule>> {
    let s = sheet(wb, sheet_id)?;
    if !wb.parsed[&s.part_path].has_cf {
        return Ok(vec![]);
    }
    let x = wb.package.read_part_xml_utf8(&s.part_path)?;
    read_cf(wb, s, &x, true)
}
fn read_cf(
    wb: &XlsxWorkbook,
    s: &SheetInfo,
    x: &str,
    redact: bool,
) -> Result<Vec<ConditionalFormatRule>> {
    let ns = nodes(x)?;
    let mut result = Vec::new();
    for (i, (block, n)) in entries(&ns, CF, "cfRule").into_iter().enumerate() {
        let tag = n.open(x);
        let Some(kind) = attr(tag, "type").and_then(CfRuleKind::parse) else {
            continue;
        };
        let ranges = ranges(block.open(x))?;
        let dxf_id = attr(tag, "dxfId").and_then(|v| v.parse().ok());
        let mut rule = ConditionalFormatRule {
            id: format!("cf:{}", i + 1),
            ranges,
            kind,
            priority: attr(tag, "priority")
                .and_then(|v| v.parse().ok())
                .unwrap_or(u32::MAX),
            stop_if_true: flag(tag, "stopIfTrue", false),
            operator: attr(tag, "operator").and_then(CfOperator::parse),
            formulas: n
                .children(&ns, "formula")
                .map(|c| text(&x[c.body..c.close]))
                .collect::<Result<_>>()?,
            dxf_id,
            dxf: dxf_id.and_then(|id| wb.styles.dxf_style(id)).map(Box::new),
            thresholds: vec![],
            colors: vec![],
            show_value: true,
        };
        if let Some(v) = n.children(&ns, kind.token()).next() {
            rule.show_value = flag(v.open(x), "showValue", true);
            for c in v.children(&ns, "cfvo") {
                let tag = c.open(x);
                if let Some(kind) = attr(tag, "type").and_then(CfValueType::parse) {
                    rule.thresholds.push(CfValueObject {
                        kind,
                        value: attr(tag, "val").map(text).transpose()?,
                    });
                }
            }
            for c in v.children(&ns, "color") {
                rule.colors.push(color(c.open(x))?);
            }
            if kind == CfRuleKind::DataBar {
                let bar = bar_id(x, &ns, n)
                    .and_then(|id| linked_bar(x, &ns, id))
                    .and_then(|(_, c)| c.children(&ns, "x14:dataBar").next())
                    .unwrap_or(v);
                for (idx, name) in ["fillColor", "negativeFillColor", "axisColor"]
                    .iter()
                    .enumerate()
                {
                    let key = if bar.uri == xml::X14 {
                        format!("x14:{name}")
                    } else {
                        name.to_string()
                    };
                    if let Some(c) = bar.children(&ns, &key).next() {
                        if rule.colors.len() <= idx {
                            rule.colors.resize(idx + 1, StyleColor::Auto);
                        }
                        rule.colors[idx] = color(c.open(x))?;
                    };
                }
            }
        }
        if redact
            && masked(
                wb,
                s,
                &rule.ranges,
                rule.formulas
                    .iter()
                    .cloned()
                    .chain(rule.thresholds.iter().filter_map(|t| t.value.clone())),
            )
        {
            rule.formulas.clear();
            for t in &mut rule.thresholds {
                if t.kind == CfValueType::Formula {
                    t.value = None;
                }
            }
        }
        result.push(rule);
    }
    Ok(result)
}

pub fn data_validations(wb: &XlsxWorkbook, sheet_id: u32) -> Result<Vec<DataValidationRule>> {
    let s = sheet(wb, sheet_id)?;
    if !wb.parsed[&s.part_path].has_dv {
        return Ok(vec![]);
    }
    read_dv(wb, s, &wb.package.read_part_xml_utf8(&s.part_path)?, true)
}
fn read_dv(
    wb: &XlsxWorkbook,
    s: &SheetInfo,
    x: &str,
    redact: bool,
) -> Result<Vec<DataValidationRule>> {
    let ns = nodes(x)?;
    let main = entries(&ns, DV, "dataValidation")
        .into_iter()
        .map(|(_, n)| (n, false));
    // Read-only `dvx:N` rules from `extLst/ext/x14:dataValidations`.
    let ext = (ns[0].children(&ns, "extLst"))
        .flat_map(|l| l.children(&ns, "ext"))
        .flat_map(|e| e.children(&ns, "x14:dataValidations"))
        .flat_map(|g| g.children(&ns, "x14:dataValidation"))
        .map(|n| (n, true));
    let mut out = vec![];
    let mut counts = [0, 0];
    for (n, x14) in main.chain(ext) {
        let tag = n.open(x);
        let get = |k| attr(tag, k).map(text).transpose();
        let body = |c: &Element| text(&x[c.body..c.close]);
        let formula = |k: &str| match x14 {
            true => (n.children(&ns, &format!("x14:{k}")).next())
                .and_then(|c| c.children(&ns, "xm:f").next())
                .map(body)
                .transpose(),
            false => n.children(&ns, k).next().map(body).transpose(),
        };
        let k = usize::from(x14);
        counts[k] += 1;
        let mut rule = DataValidationRule {
            id: format!("{}:{}", ["dv", "dvx"][k], counts[k]),
            ranges: match n.children(&ns, "xm:sqref").next() {
                Some(s) if x14 => sqrefs(&x[s.body..s.close])?,
                _ => ranges(tag)?,
            },
            kind: ValidationKind::parse(attr(tag, "type").unwrap_or("none"))
                .ok_or_else(|| invalid("validation type"))?,
            operator: attr(tag, "operator").and_then(ValidationOp::parse),
            formula1: formula("formula1")?,
            formula2: formula("formula2")?,
            allow_blank: flag(tag, "allowBlank", false),
            show_dropdown: !flag(tag, "showDropDown", false),
            show_input_message: flag(tag, "showInputMessage", false),
            prompt_title: get("promptTitle")?,
            prompt: get("prompt")?,
            show_error_message: flag(tag, "showErrorMessage", false),
            error_title: get("errorTitle")?,
            error: get("error")?,
            error_style: attr(tag, "errorStyle")
                .and_then(ValidationAlert::parse)
                .unwrap_or(ValidationAlert::Stop),
        };
        if redact
            && masked(
                wb,
                s,
                &rule.ranges,
                rule.formula1.iter().chain(&rule.formula2).cloned(),
            )
        {
            rule.formula1 = None;
            rule.formula2 = None;
        }
        out.push(rule);
    }
    Ok(out)
}

fn change(
    s: &SheetInfo,
    kind: &str,
    id: String,
    action: &str,
    address: Option<String>,
) -> Vec<ObjectChange> {
    vec![ObjectChange {
        sheet: Some(s.name.clone()),
        kind: kind.into(),
        id,
        action: action.into(),
        address,
    }]
}
fn bit(b: bool) -> &'static str {
    ["0", "1"][usize::from(b)]
}
fn attrs(mut tag: String, fields: &[(&str, Option<&str>)]) -> String {
    for &(k, v) in fields {
        tag = attribute(&tag, k, v.map(xml_escape_attr).as_deref());
    }
    tag
}
fn index(id: &str, kind: &str, len: usize) -> Result<usize> {
    id.strip_prefix(kind)
        .and_then(|n| n.parse::<usize>().ok())
        .filter(|i| *i > 0 && *i <= len)
        .map(|i| i - 1)
        .ok_or_else(|| invalid("unknown rule ID"))
}

// Replace only modeled children, keeping extension lists and vendor attributes.
fn render(
    x: &str,
    ns: &[Element],
    old: Option<&Element>,
    tag: String,
    body: String,
    owned: &[&str],
) -> Result<String> {
    let name = tag[1..]
        .split([' ', '\t', '\n', '\r', '/', '>'])
        .next()
        .unwrap();
    let out = if let Some(n) = old.filter(|n| n.body < n.end) {
        let mut edits = vec![(0..n.body - n.start, tag)];
        for c in ns.iter().filter(|c| {
            c.depth == n.depth + 1
                && c.start >= n.body
                && c.end <= n.close
                && owned.contains(&c.name.as_str())
        }) {
            edits.push((c.start - n.start..c.end - n.start, String::new()));
        }
        edits.push((n.body - n.start..n.body - n.start, body));
        splice(&x[n.start..n.end], edits)
    } else {
        format!("{}>{body}</{name}>", tag.trim_end_matches("/>"))
    };
    xml::validate_xml10_str("rule", &out)?;
    Ok(out)
}

#[allow(dead_code)] // Stage 4B wires these writers into the sequential executor.
pub(crate) fn apply_validation_edit(
    w: &mut WorkingParts,
    wb: &XlsxWorkbook,
    edit: &ValidationEdit,
) -> Result<Vec<ObjectChange>> {
    use ValidationEdit::*;
    let (sid, id, rule) = match edit {
        Upsert { sheet_id, rule } => (*sheet_id, &rule.id, Some(rule)),
        Delete { sheet_id, id } => (*sheet_id, id, None),
    };
    let s = sheet(wb, sid)?;
    let x = w.xml(&s.part_path)?;
    let ns = nodes(&x)?;
    let items = entries(&ns, DV, "dataValidation");
    let group = ns[0].children(&ns, DV).next();
    let old = if id.is_empty() && rule.is_some() {
        None
    } else {
        Some(items[index(id, "dv:", items.len())?].1)
    };
    let p = prefix(old.or(group).unwrap_or(&ns[0]).open(&x));
    let mut count = items.len();
    let mut address = None;
    let mut body = String::new();
    if let Some(r) = rule {
        let refs = sqref(&r.ranges)?;
        let tag = attrs(
            old.map_or_else(|| format!("<{p}dataValidation/>"), |n| n.open(&x).into()),
            &[
                ("sqref", Some(&refs)),
                ("type", Some(r.kind.token())),
                ("operator", r.operator.map(ValidationOp::token)),
                ("allowBlank", Some(bit(r.allow_blank))),
                ("showDropDown", Some(bit(!r.show_dropdown))),
                ("showInputMessage", Some(bit(r.show_input_message))),
                ("promptTitle", r.prompt_title.as_deref()),
                ("prompt", r.prompt.as_deref()),
                ("showErrorMessage", Some(bit(r.show_error_message))),
                ("errorStyle", Some(r.error_style.token())),
                ("errorTitle", r.error_title.as_deref()),
                ("error", r.error.as_deref()),
            ],
        );
        address = Some(refs);
        for (k, f) in [("formula1", &r.formula1), ("formula2", &r.formula2)] {
            if let Some(f) = f {
                body += &format!("<{p}{k}>{}</{p}{k}>", xml_escape_text(f));
            }
        }
        body = render(&x, &ns, old, tag, body, &["formula1", "formula2"])?;
        count += usize::from(old.is_none());
    } else {
        count -= 1;
    }
    let mut out = if let Some(n) = old {
        let n = if count == 0 { group.unwrap() } else { n };
        splice(&x, vec![(n.start..n.end, body)])
    } else {
        splice_container_child(&x, DV, &format!("<{p}{DV}>"), &body)?
    };
    if count > 0 {
        let ns = nodes(&out)?;
        let g = ns[0].children(&ns, DV).next().unwrap();
        out = splice(
            &out,
            vec![(
                g.start..g.body,
                attribute(g.open(&out), "count", Some(&count.to_string())),
            )],
        );
    }
    w.put(&s.part_path, out);
    let id = if old.is_none() {
        format!("dv:{count}")
    } else {
        id.clone()
    };
    let action = if rule.is_some() { "upsert" } else { "delete" };
    Ok(change(s, "validation", id, action, address))
}

fn bar_id<'a>(x: &'a str, ns: &[Element], rule: &Element) -> Option<&'a str> {
    let n = ns
        .iter()
        .find(|n| n.name == "x14:id" && n.start >= rule.body && n.end <= rule.close)?;
    Some(x[n.body..n.close].trim())
}
fn linked_bar<'a>(x: &str, ns: &'a [Element], id: &str) -> Option<(&'a Element, &'a Element)> {
    ns.iter()
        .filter(|g| g.name == "x14:conditionalFormatting")
        .find_map(|g| {
            g.children(ns, "x14:cfRule")
                .find(|n| attr(n.open(x), "id") == Some(id))
                .map(|n| (g, n))
        })
}

// Excel links extra data bar colors to the main rule through an x14 GUID.
fn sync_bar(x: String, id: &str, rule: Option<&ConditionalFormatRule>) -> Result<String> {
    let ns = nodes(&x)?;
    let old = linked_bar(&x, &ns, id);
    let Some(r) = rule.filter(|r| r.kind == CfRuleKind::DataBar) else {
        if let Some((g, n)) = old {
            let remove = if g.children(&ns, "x14:cfRule").count() == 1 {
                g
            } else {
                n
            };
            return Ok(splice(&x, vec![(remove.start..remove.end, String::new())]));
        }
        return Ok(x);
    };
    let refs = sqref(&r.ranges)?;
    let mut body = String::new();
    for t in &r.thresholds {
        let ty = t.kind.token();
        let f = t
            .value
            .as_ref()
            .map(|v| format!("<xm:f>{}</xm:f>", xml_escape_text(v)))
            .unwrap_or_default();
        body += &format!(r#"<x14:cfvo type="{ty}">{f}</x14:cfvo>"#);
    }
    for (k, c) in ["fillColor", "negativeFillColor", "axisColor"]
        .into_iter()
        .zip(&r.colors)
    {
        body += &color_xml("x14:", k, c);
    }
    let decl = format!(r#"xmlns:x14="{}" xmlns:xm="{}""#, xml::X14, xml::XM);
    if let Some((g, n)) = old {
        let bar = n
            .children(&ns, "x14:dataBar")
            .next()
            .ok_or_else(|| invalid("missing linked data bar"))?;
        let tag = attrs(
            bar.open(&x).into(),
            &[("xmlns:x14", Some(xml::X14)), ("xmlns:xm", Some(xml::XM))],
        );
        let new = render(
            &x,
            &ns,
            Some(bar),
            tag,
            body,
            &[
                "x14:cfvo",
                "x14:fillColor",
                "x14:negativeFillColor",
                "x14:axisColor",
            ],
        )?;
        let mut edits = vec![(bar.start..bar.end, new)];
        if let Some(a) = g.children(&ns, "xm:sqref").next() {
            edits.push((a.body..a.close, refs));
        }
        return Ok(splice(&x, edits));
    }
    let snippet = format!(
        r#"<x14:conditionalFormatting {decl}><x14:cfRule type="dataBar" id="{}"><x14:dataBar>{body}</x14:dataBar></x14:cfRule><xm:sqref>{refs}</xm:sqref></x14:conditionalFormatting>"#,
        xml_escape_attr(id)
    );
    xml::validate_xml10_str("dataBar", &snippet)?;
    if let Some(group) = ns
        .iter()
        .find(|n| n.name == "x14:conditionalFormattings" && n.depth == 3 && n.close < n.end)
    {
        return Ok(splice(&x, vec![(group.close..group.close, snippet)]));
    }
    let p = prefix(ns[0].open(&x));
    let ext = format!(
        r#"<{p}ext uri="{{78C0D931-6437-407d-A8EE-F0AAD7539E65}}" {decl}><x14:conditionalFormattings>{snippet}</x14:conditionalFormattings></{p}ext>"#
    );
    splice_container_child(&x, "extLst", &format!("<{p}extLst>"), &ext)
}

#[allow(dead_code)] // Stage 4B sequential executor.
pub(crate) fn apply_rule_edit(
    w: &mut WorkingParts,
    wb: &XlsxWorkbook,
    edit: &RuleEdit,
) -> Result<Vec<ObjectChange>> {
    use RuleEdit::*;
    let sid = match edit {
        Upsert { sheet_id, .. } | Delete { sheet_id, .. } | Reorder { sheet_id, .. } => *sheet_id,
    };
    let s = sheet(wb, sid)?;
    let x = w.xml(&s.part_path)?;
    let ns = nodes(&x)?;
    let items = entries(&ns, CF, "cfRule");
    let len = items.len();
    let (id, rule) = match edit {
        Upsert { rule, .. } => (&rule.id, Some(rule)),
        Delete { id, .. } => (id, None),
        Reorder { ids, .. } => {
            // Listed rules trade their priority slots; unsupported ones keep theirs.
            let tag = |i: usize| items[i].1.open(&x);
            let listed: BTreeSet<_> = (0..len)
                .filter(|&i| attr(tag(i), "type").and_then(CfRuleKind::parse).is_some())
                .collect();
            let mut slots: Vec<u32> = (listed.iter())
                .map(|&i| {
                    attr(tag(i), "priority")
                        .and_then(|p| p.parse().ok())
                        .unwrap_or(0)
                })
                .collect();
            slots.sort_unstable();
            // Duplicate or missing priorities become distinct increasing slots.
            let mut next = 1;
            for slot in &mut slots {
                *slot = (*slot).max(next);
                next = *slot + 1;
            }
            let mut seen = BTreeSet::new();
            let mut edits = vec![];
            for (id, slot) in ids.iter().zip(&slots) {
                let i = index(id, "cf:", len)?;
                if !listed.contains(&i) || !seen.insert(i) {
                    return Err(invalid("duplicate or unsupported rule ID"));
                }
                let n = items[i].1;
                edits.push((
                    n.start..n.body,
                    attribute(n.open(&x), "priority", Some(&slot.to_string())),
                ));
            }
            if ids.len() != listed.len() {
                return Err(invalid("incomplete rule order"));
            }
            w.put(&s.part_path, splice(&x, edits));
            return Ok(change(s, CF, ids.join(" "), "reorder", None));
        }
    };
    let old = if id.is_empty() && rule.is_some() {
        None
    } else {
        Some(items[index(id, "cf:", len)?])
    };
    let mut edits = vec![];
    let mut append = None;
    let mut address = None;
    let mut new_id = id.clone();
    let mut guid = old.and_then(|(_, n)| bar_id(&x, &ns, n)).map(str::to_owned);
    if let Some(r) = rule {
        let refs = sqref(&r.ranges)?;
        address = Some(refs.clone());
        let target = old.map(|(_, n)| n);
        let p = prefix(target.unwrap_or(&ns[0]).open(&x));
        let dxf = match &r.dxf {
            Some(d)
                if r.dxf_id.and_then(|id| wb.styles.dxf_style(id)).as_ref() != Some(d.as_ref()) =>
            {
                Some(styles::ensure_dxf(w, wb, d)?)
            }
            _ => r.dxf_id,
        };
        let priority = if r.priority == 0 {
            items
                .iter()
                .filter_map(|(_, n)| attr(n.open(&x), "priority")?.parse::<u32>().ok())
                .max()
                .unwrap_or(0)
                .saturating_add(1)
        } else {
            r.priority
        };
        let tag = attrs(
            target.map_or_else(|| format!("<{p}cfRule/>"), |n| n.open(&x).into()),
            &[
                ("type", Some(r.kind.token())),
                ("priority", Some(&priority.to_string())),
                ("stopIfTrue", Some(bit(r.stop_if_true))),
                ("operator", r.operator.map(CfOperator::token)),
                ("dxfId", dxf.map(|i| i.to_string()).as_deref()),
            ],
        );
        let mut body = String::new();
        for f in &r.formulas {
            body += &format!("<{p}formula>{}</{p}formula>", xml_escape_text(f));
        }
        if matches!(r.kind, CfRuleKind::ColorScale | CfRuleKind::DataBar) {
            let name = r.kind.token();
            let bar = r.kind == CfRuleKind::DataBar;
            let count = r.thresholds.len();
            if (bar && (count != 2 || !(1..=3).contains(&r.colors.len())))
                || (!bar && (!(2..=3).contains(&count) || r.colors.len() != count))
            {
                return Err(invalid("invalid CF stops"));
            }
            let visual = target.and_then(|n| n.children(&ns, name).next());
            let mut start =
                visual.map_or_else(|| format!("<{p}{name}/>"), |n| n.open(&x).to_owned());
            if bar {
                start = attribute(&start, "showValue", Some(bit(r.show_value)));
            }
            let mut stops = String::new();
            for t in &r.thresholds {
                stops += &attrs(
                    format!("<{p}cfvo/>"),
                    &[("type", Some(t.kind.token())), ("val", t.value.as_deref())],
                );
            }
            for c in r.colors.iter().take(if bar { 1 } else { count }) {
                stops += &color_xml(p, "color", c);
            }
            let kinds = [
                "cfvo",
                "color",
                "fillColor",
                "negativeFillColor",
                "axisColor",
            ];
            body += &render(&x, &ns, visual, start, stops, &kinds)?;
            if bar && r.colors.len() > 1 && guid.is_none() {
                let mut used = ns
                    .iter()
                    .filter_map(|n| attr(n.open(&x), "id").map(str::to_owned))
                    .collect();
                let key = xml::next_guid(&format!("{}:{refs}:{len}", s.part_path), &mut used);
                body += &format!(
                    r#"<{p}extLst><{p}ext uri="{{B025F937-C7B1-47D3-B67F-A62EFF666E3E}}" xmlns:x14="{}"><x14:id>{key}</x14:id></{p}ext></{p}extLst>"#,
                    xml::X14
                );
                guid = Some(key);
            }
        }
        let snippet = render(
            &x,
            &ns,
            target,
            tag,
            body,
            &["formula", "colorScale", "dataBar"],
        )?;
        if let Some((g, n)) = old.filter(|(g, _)| {
            g.children(&ns, "cfRule").count() == 1
                || ranges(g.open(&x)).ok().as_ref() == Some(&r.ranges)
        }) {
            edits.push((g.start..g.body, attribute(g.open(&x), "sqref", Some(&refs))));
            edits.push((n.start..n.end, snippet));
        } else {
            let p = prefix(ns[0].open(&x));
            append = Some(format!("<{p}{CF} sqref=\"{refs}\">{snippet}</{p}{CF}>"));
            new_id = format!("cf:{}", len + usize::from(old.is_none()));
        }
    }
    if rule.is_none() || append.is_some() {
        if let Some((g, n)) = old {
            let n = if g.children(&ns, "cfRule").count() == 1 {
                g
            } else {
                n
            };
            edits.push((n.start..n.end, String::new()));
        }
    }
    let mut out = splice(&x, edits);
    if let Some(block) = append {
        out = append_worksheet_child_ordered(&out, CF, &block)?;
    }
    if let Some(key) = guid {
        out = sync_bar(out, &key, rule)?;
    }
    w.put(&s.part_path, out);
    let action = if rule.is_some() { "upsert" } else { "delete" };
    Ok(change(s, CF, new_id, action, address))
}

fn raw(f: &str) -> &str {
    f.trim().strip_prefix('=').unwrap_or(f.trim()).trim()
}
fn literal(f: &str) -> Option<String> {
    Some(
        f.strip_prefix('"')?
            .strip_suffix('"')?
            .replace("\"\"", "\""),
    )
}
fn display(v: &CellValue) -> String {
    match v {
        CellValue::Empty => String::new(),
        CellValue::Text(t) | CellValue::Error(t) => t.clone(),
        CellValue::Number(n) => n.to_string(),
        CellValue::Bool(b) => b.to_string().to_ascii_uppercase(),
    }
}
fn target(wb: &XlsxWorkbook, s: &SheetInfo, f: &str) -> Result<SheetTarget> {
    let scope = wb.parsed[&s.part_path].view.workbook_tab_index as u32;
    let name = [Some(scope), None].into_iter().find_map(|scope| {
        wb.defined_names
            .iter()
            .find(|n| n.local_sheet_id == scope && same(&n.name, f))
    });
    let mut t = SheetTarget::parse(name.map_or(f, |n| raw(&n.formula)), Some(&s.name))
        .map_err(|_| XlsxError::CalcUnavailable)?;
    if let Some(s) = wb.info.sheets.iter().find(|s| same(&s.name, &t.sheet)) {
        t.sheet = s.name.clone();
    }
    Ok(t)
}
pub fn resolve_list_options(
    wb: &XlsxWorkbook,
    sheet_id: u32,
    rule: &DataValidationRule,
) -> Result<Vec<String>> {
    let s = sheet(wb, sheet_id)?;
    let w = WorkingParts::new(&wb.package);
    let fs = rule.formula1.iter().map(|f| raw(f).to_owned());
    let values = engine_values(wb, &w, s, &[], fs.filter(|f| !plain(wb, s, f)).collect())?;
    list(wb, s, rule, &[], &values)
}
type Values = BTreeMap<String, Vec<CellValue>>;
/// Whether the reader resolves `f` without the engine: a literal or a reference.
fn plain(wb: &XlsxWorkbook, s: &SheetInfo, f: &str) -> bool {
    f.parse::<f64>().is_ok()
        || literal(f).is_some()
        || ["TRUE", "FALSE"].iter().any(|b| same(f, b))
        || target(wb, s, f).is_ok()
}
/// One engine pass over `fs`, each `Err` where IronCalc cannot compute it. One it does not
/// even accept fails the pass, with its index in `rejected`.
fn engine(
    wb: &XlsxWorkbook,
    w: &WorkingParts,
    s: &SheetInfo,
    overrides: &[Override],
    fs: Vec<String>,
    rejected: &mut Option<usize>,
) -> Result<Vec<(String, Result<Vec<CellValue>>)>> {
    if fs.is_empty() {
        return Ok(vec![]);
    }
    #[cfg(feature = "calc")]
    {
        let id = s.sheet_id;
        let values = crate::calc::eval_formula_values_working(wb, w, id, overrides, &fs, rejected)?;
        Ok(fs.into_iter().zip(values).collect())
    }
    #[cfg(not(feature = "calc"))]
    {
        let _ = (wb, w, s, overrides, rejected);
        Err(XlsxError::CalcUnavailable)
    }
}
fn engine_values(
    wb: &XlsxWorkbook,
    w: &WorkingParts,
    s: &SheetInfo,
    overrides: &[Override],
    fs: Vec<String>,
) -> Result<Values> {
    (engine(wb, w, s, overrides, fs, &mut None)?.into_iter())
        .map(|(f, v)| Ok((f, v?)))
        .collect()
}
fn list(
    wb: &XlsxWorkbook,
    s: &SheetInfo,
    r: &DataValidationRule,
    overrides: &[Override],
    computed: &Values,
) -> Result<Vec<String>> {
    let f = raw(r
        .formula1
        .as_deref()
        .ok_or_else(|| invalid("missing list source"))?);
    if let Some(s) = literal(f) {
        return Ok(s.split(',').map(str::to_owned).collect());
    }
    if let Some(v) = computed.get(f) {
        return Ok(v
            .iter()
            .filter(|v| **v != CellValue::Empty)
            .map(display)
            .collect());
    }
    let t = target(wb, s, f)?;
    let (info, cells) = reader::sheet_cells(wb, &t.sheet)?;
    let mut values = BTreeMap::new();
    for c in cells.iter().filter(|c| contains(t.range, c.coord)) {
        values.insert(c.coord, reader::cell_value(wb, &info.part_path, c)?);
    }
    for (id, c, v) in overrides {
        if *id == info.sheet_id && contains(t.range, *c) {
            if let Some(value) = scalar_edit(v) {
                values.insert(*c, value);
            }
        }
    }
    Ok(values
        .values()
        .filter(|v| **v != CellValue::Empty)
        .map(display)
        .collect())
}
fn scalar_edit(v: &EditValue) -> Option<CellValue> {
    Some(match v {
        EditValue::Number(n) => CellValue::Number(*n),
        EditValue::Text(t) => CellValue::Text(t.clone()),
        EditValue::Bool(b) => CellValue::Bool(*b),
        EditValue::Error(t) => CellValue::Error(t.clone()),
        EditValue::Empty => CellValue::Empty,
        EditValue::Formula(_) => return None,
    })
}
fn scalar(
    wb: &XlsxWorkbook,
    s: &SheetInfo,
    f: &str,
    overrides: &[Override],
    computed: &Values,
) -> Result<CellValue> {
    let f = raw(f);
    if let Some(v) = computed.get(f) {
        return Ok(v.first().cloned().unwrap_or(CellValue::Empty));
    }
    if let Ok(n) = f.parse::<f64>() {
        return Ok(CellValue::Number(n));
    }
    if let Some(t) = literal(f) {
        return Ok(CellValue::Text(t));
    }
    if ["TRUE", "FALSE"].iter().any(|b| same(f, b)) {
        return Ok(CellValue::Bool(same(f, "TRUE")));
    }
    let t = target(wb, s, f)?;
    if !t.range.is_single() {
        return Err(XlsxError::CalcUnavailable);
    }
    let (info, _) = reader::sheet_cells(wb, &t.sheet)?;
    if let Some((_, _, v)) = overrides
        .iter()
        .rev()
        .find(|(id, c, _)| *id == info.sheet_id && *c == t.range.start)
    {
        if let Some(value) = scalar_edit(v) {
            return Ok(value);
        }
    }
    Ok(wb.get_cell(&t.sheet, t.range.start)?.value)
}
fn compare<T: PartialOrd>(op: ValidationOp, x: T, a: T, b: Option<T>) -> bool {
    use ValidationOp::*;
    match op {
        Between | NotBetween => {
            b.is_some_and(|b| ((a <= x && x <= b) || (b <= x && x <= a)) == (op == Between))
        }
        Equal => x == a,
        NotEqual => x != a,
        GreaterThan => x > a,
        LessThan => x < a,
        GreaterThanOrEqual => x >= a,
        LessThanOrEqual => x <= a,
    }
}
fn number(v: &CellValue) -> Option<f64> {
    match v {
        CellValue::Number(n) if n.is_finite() => Some(*n),
        _ => None,
    }
}
fn static_validation(
    wb: &XlsxWorkbook,
    s: &SheetInfo,
    c: CellCoord,
    v: &CellValue,
    r: &DataValidationRule,
    overrides: &[Override],
    computed: &Values,
) -> Result<bool> {
    use ValidationKind::*;
    let x = match r.kind {
        Any => return Ok(true),
        List => {
            return Ok(list(wb, s, r, overrides, computed)?
                .iter()
                .any(|t| same(t, &display(v))))
        }
        TextLength => display(v).chars().count() as f64,
        _ => {
            let Some(n) = number(v) else { return Ok(false) };
            // Compare serials directly, including Excel's fictitious 1900-02-29.
            if (r.kind == Whole && n.fract() != 0.0)
                || (r.kind == Time && !(0.0..1.0).contains(&n))
                || (r.kind == Date && crate::format_excel_date(n, wb.info.date1904).is_none())
            {
                return Ok(false);
            }
            n
        }
    };
    let bound = |f: &String| -> Result<f64> {
        let f = shift_formula(f, origin(&r.ranges), c);
        number(&scalar(wb, s, &f, overrides, computed)?)
            .ok_or_else(|| invalid("non-numeric validation bound"))
    };
    let op = r.operator.unwrap_or(ValidationOp::Between);
    let a = r
        .formula1
        .as_ref()
        .ok_or_else(|| invalid("missing validation bound"))?;
    let b = if matches!(op, ValidationOp::Between | ValidationOp::NotBetween) {
        r.formula2.as_ref().map(bound).transpose()?
    } else {
        None
    };
    Ok(compare(op, x, bound(a)?, b))
}
fn alert(r: &DataValidationRule) -> ValidationResult {
    let title = r.error_title.clone();
    let message = r
        .error
        .clone()
        .unwrap_or_else(|| "Value violates data validation".into());
    match r.error_style {
        ValidationAlert::Stop => ValidationResult::Stop { title, message },
        ValidationAlert::Warning => ValidationResult::Warning { title, message },
        ValidationAlert::Information => ValidationResult::Info { title, message },
    }
}
fn predicate(f: &str, from: CellCoord, to: CellCoord) -> String {
    format!("={}", shift_formula(raw(f), from, to))
}
fn predicates(
    wb: &XlsxWorkbook,
    w: &WorkingParts,
    id: u32,
    overrides: &[Override],
    fs: &[(CellRange, String)],
    rejected: &mut Option<usize>,
) -> Result<BTreeMap<(usize, CellCoord), bool>> {
    if fs.is_empty() {
        return Ok(BTreeMap::new());
    }
    #[cfg(feature = "calc")]
    {
        crate::calc::eval_boolean_formulas_working(wb, w, id, overrides, fs, rejected)
    }
    #[cfg(not(feature = "calc"))]
    {
        let _ = (wb, w, id, overrides, rejected);
        Err(XlsxError::CalcUnavailable)
    }
}

pub fn validate_cell_value(
    wb: &XlsxWorkbook,
    sheet_id: u32,
    coord: CellCoord,
    candidate: &CellValue,
    overrides: &[(u32, CellCoord, EditValue)],
) -> Result<ValidationResult> {
    let s = sheet(wb, sheet_id)?;
    let x = wb.package.read_part_xml_utf8(&s.part_path)?;
    let rules = read_dv(wb, s, &x, false)?;
    let mut edits = overrides.to_vec();
    if !edits
        .iter()
        .any(|(id, c, _)| (*id, *c) == (sheet_id, coord))
    {
        let value = match candidate {
            CellValue::Empty => EditValue::Empty,
            CellValue::Text(t) => EditValue::Text(t.clone()),
            CellValue::Number(n) => EditValue::Number(*n),
            CellValue::Bool(b) => EditValue::Bool(*b),
            CellValue::Error(t) => EditValue::Error(t.clone()),
        };
        edits.push((sheet_id, coord, value));
    }
    let w = WorkingParts::new(&wb.package);
    let mut results = validate_sheet(wb, &w, s, &rules, &[(coord, candidate)], &edits)?;
    Ok(results.remove(&coord).unwrap_or(ValidationResult::Valid))
}
/// Errors name the rule they come from. A traced batch also fails, instead of rejecting the
/// input, when a Stop rule's custom formula gives an error value rather than false.
fn validate_sheet(
    wb: &XlsxWorkbook,
    w: &WorkingParts,
    s: &SheetInfo,
    rules: &[DataValidationRule],
    cells: &[(CellCoord, &CellValue)],
    overrides: &[Override],
) -> std::result::Result<BTreeMap<CellCoord, ValidationResult>, Keyed> {
    let traced = w.trace.is_some();
    let blame = |r: &DataValidationRule, mut error| {
        // Engine messages quote the formula, which may belong to a hidden cell.
        match &mut error {
            XlsxError::UncomputableFormula { detail, .. } if traced => {
                *detail = "evaluation failed".into()
            }
            XlsxError::Xml { part, message } if traced && part == "IronCalc" => {
                *message = "invalid validation formula".into()
            }
            _ => {}
        }
        let (sheet_id, id) = (s.sheet_id, r.id.clone());
        Keyed::new(error, FailureKey::Validation { sheet_id, id })
    };
    let mut fs = vec![];
    let mut pending = vec![];
    let mut checks = vec![];
    for &(c, v) in cells {
        if !c.is_valid() {
            return Err(XlsxError::InvalidAddress(c.to_a1()).into());
        }
        for r in rules
            .iter()
            .filter(|r| r.ranges.iter().any(|&a| contains(a, c)))
        {
            if r.allow_blank && *v == CellValue::Empty {
                continue;
            }
            if r.kind == ValidationKind::Custom {
                let f = r
                    .formula1
                    .as_deref()
                    .ok_or_else(|| blame(r, invalid("missing custom predicate")))?;
                fs.push((CellRange::single(c), predicate(f, origin(&r.ranges), c)));
                pending.push((c, r));
            } else {
                checks.push((c, v, r));
            }
        }
    }
    // Bounds and list sources that are not literals or references take one engine pass.
    let operands = checks.iter().flat_map(|&(c, _, r)| {
        let shift = move |f: &String| raw(&shift_formula(f, origin(&r.ranges), c)).to_owned();
        let fs: Vec<_> = match r.kind {
            ValidationKind::Any => vec![],
            ValidationKind::List => r.formula1.iter().map(|f| raw(f).to_owned()).collect(),
            _ => r.formula1.iter().chain(&r.formula2).map(shift).collect(),
        };
        fs.into_iter().map(move |f| (f, r))
    });
    let mut needed = BTreeMap::new();
    for (f, r) in operands.filter(|(f, _)| !plain(wb, s, f)) {
        needed.entry(f).or_insert(r);
    }
    let mut computed = Values::new();
    let mut rejected = None;
    let fs_needed = needed.keys().cloned().collect();
    let values =
        engine(wb, w, s, overrides, fs_needed, &mut rejected).map_err(|e| {
            match rejected.and_then(|i| needed.values().nth(i)) {
                Some(r) => blame(r, e),
                None => e.into(),
            }
        })?;
    for (f, v) in values {
        let v = v.map_err(|e| blame(needed[&f], e))?;
        computed.insert(f, v);
    }
    let mut failures = vec![];
    for (c, v, r) in checks {
        if !static_validation(wb, s, c, v, r, overrides, &computed).map_err(|e| blame(r, e))? {
            failures.push((c, r));
        }
    }
    let custom = pending.len();
    if traced {
        let probe = |(at, f): &(CellRange, String)| (*at, format!("=ISERROR({})", raw(f)));
        let probes: Vec<_> = fs.iter().map(probe).collect();
        fs.extend(probes);
    }
    let mut rejected = None;
    let hits =
        predicates(wb, w, s.sheet_id, overrides, &fs, &mut rejected).map_err(
            |e| match rejected {
                Some(i) => blame(pending[i % custom].1, e),
                None => e.into(),
            },
        )?;
    for (i, (c, r)) in pending.into_iter().enumerate() {
        if hits[&(i, c)] {
            continue;
        }
        if traced && r.error_style == ValidationAlert::Stop && hits[&(i + custom, c)] {
            let error = XlsxError::UncomputableFormula {
                sheet: s.name.clone(),
                coord: c.to_a1(),
                detail: String::new(),
            };
            return Err(blame(r, error));
        }
        failures.push((c, r));
    }
    // Overlapping rules keep the most restrictive alert.
    failures.sort_by_key(|(_, r)| match r.error_style {
        ValidationAlert::Stop => 0,
        ValidationAlert::Warning => 1,
        ValidationAlert::Information => 2,
    });
    let mut results = BTreeMap::new();
    for (c, r) in failures {
        results.entry(c).or_insert_with(|| alert(r));
    }
    Ok(results)
}

/// Pass the final parsed workbook and overlay after recalculation, with the
/// original 1-based edit index, sheet ID and coordinate of each changed cell.
/// Stop is atomic. Other alerts are returned to the caller in edit order.
pub(crate) fn validate_batch(
    w: &WorkingParts,
    wb: &XlsxWorkbook,
    changes: &[(usize, u32, CellCoord)],
) -> std::result::Result<Vec<ValidationNotice>, Keyed> {
    let mut alerts = vec![];
    for id in changes.iter().map(|e| e.1).collect::<BTreeSet<_>>() {
        let s = sheet(wb, id)?;
        let d = &wb.parsed[&s.part_path];
        if !d.has_dv {
            continue;
        }
        let rules = read_dv(wb, s, &w.xml(&s.part_path)?, false)?;
        if rules.is_empty() {
            continue;
        }
        let values = (changes.iter().filter(|e| e.1 == id))
            .map(|&(_, _, c)| {
                let raw = d.cell(c);
                let value = raw.map(|raw| reader::cell_value(wb, &s.part_path, raw));
                Ok((c, value.transpose()?.unwrap_or(CellValue::Empty)))
            })
            .collect::<Result<Vec<_>>>()?;
        let selected: Vec<_> = values.iter().map(|(c, v)| (*c, v)).collect();
        let failed = validate_sheet(wb, w, s, &rules, &selected, &[])?;
        for &(index, _, c) in changes.iter().filter(|e| e.1 == id) {
            if let Some(result) = failed.get(&c) {
                alerts.push((index, id, c, result.clone()));
            }
        }
    }
    alerts.sort_by_key(|a| a.0);
    let notices: Result<_> = alerts
        .into_iter()
        .map(|(index, id, coord, result)| {
            let sheet = sheet(wb, id)?.name.clone();
            match result {
                ValidationResult::Stop { title, message } => Err(XlsxError::ValidationFailed {
                    index,
                    sheet,
                    coord: coord.to_a1(),
                    style: ValidationAlert::Stop,
                    title,
                    message,
                }),
                result => Ok(ValidationNotice {
                    index,
                    sheet,
                    coord,
                    result,
                }),
            }
        })
        .collect();
    Ok(notices?)
}

/// Effective style for a matching cell. Signed bar widths are relative to
/// the full scale, with an axis measured from the left edge.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct EvaluatedCf {
    pub style: ResolvedStyle,
    pub bar_fraction: Option<f64>,
    pub bar_color: Option<StyleColor>,
    pub axis_color: Option<StyleColor>,
    pub axis: Option<f64>,
    pub show_value: bool,
}
fn overlay(style: &mut ResolvedStyle, d: &DxfStyle) {
    macro_rules! copy {
        ($dst:expr,$src:expr,$($field:ident),+) => {
            $(if let Some(v)=&$src.$field { $dst.$field=v.clone(); })+
        }
    }
    if let Some(f) = &d.font {
        copy!(style.font, f, name, size_pt, bold, italic, strike, underline);
        if f.color.is_some() {
            style.font.color.clone_from(&f.color);
        }
    }
    if let Some(f) = &d.fill {
        let base = &mut style.fill;
        match f.pattern.as_deref() {
            // A DXF solid fill, including one with its pattern omitted, shows bgColor.
            p @ (None | Some("solid")) => {
                if let Some(c) = f.bg_color.as_ref().or(f.fg_color.as_ref()) {
                    *base = FillStyle {
                        pattern: Some("solid".into()),
                        fg_color: Some(c.clone()),
                        bg_color: None,
                    };
                } else if p.is_some() {
                    base.pattern = Some("solid".into());
                }
            }
            Some("none") => {
                *base = FillStyle {
                    pattern: Some("none".into()),
                    ..Default::default()
                }
            }
            Some(p) => {
                base.pattern = Some(p.into());
                base.fg_color = f.fg_color.clone().or(base.fg_color.take());
                base.bg_color = f.bg_color.clone().or(base.bg_color.take());
            }
        }
    }
    if let Some(b) = &d.border {
        let dest = &mut style.border;
        for (edge, patch) in [
            (&mut dest.left, &b.left),
            (&mut dest.right, &b.right),
            (&mut dest.top, &b.top),
            (&mut dest.bottom, &b.bottom),
        ] {
            if patch.style != BorderLineStyle::None {
                edge.style = patch.style;
            }
            if patch.color.is_some() {
                edge.color.clone_from(&patch.color);
            }
        }
    }
    if d.num_fmt.is_some() {
        style.num_fmt.clone_from(&d.num_fmt);
    }
}
fn threshold(t: &CfValueObject, sorted: &[f64], computed: &Values) -> Option<f64> {
    use CfValueType::*;
    let (lo, hi) = (*sorted.first()?, *sorted.last()?);
    let value = || {
        t.value
            .as_deref()?
            .parse::<f64>()
            .ok()
            .filter(|v| v.is_finite())
    };
    Some(match t.kind {
        Min => lo,
        Max => hi,
        Num => value()?,
        Percent => lo + (hi - lo) * (value()? / 100.).clamp(0., 1.),
        Percentile => {
            let pos = (sorted.len() - 1) as f64 * (value()? / 100.).clamp(0., 1.);
            let a = sorted[pos.floor() as usize];
            a + (sorted[pos.ceil() as usize] - a) * pos.fract()
        }
        Formula => number(computed.get(raw(t.value.as_deref()?))?.first()?)?,
    })
}
fn interpolate(colors: &[StyleColor], stops: &[f64], x: f64) -> Option<StyleColor> {
    let i = usize::from(stops.len() == 3 && x > stops[1]);
    let (a, b) = (colors.get(i)?, colors.get(i + 1)?);
    let (lo, hi) = (stops[i], *stops.get(i + 1)?);
    if x <= lo || hi <= lo {
        return Some(a.clone());
    }
    if x >= hi {
        return Some(b.clone());
    }
    let t = (x - lo) / (hi - lo);
    let rgb = |c: &StyleColor| match c {
        StyleColor::Rgb(s) => u32::from_str_radix(s.trim_start_matches('#'), 16).ok(),
        _ => None,
    };
    let (Some(u), Some(v)) = (rgb(a), rgb(b)) else {
        return Some(if t < 0.5 { a } else { b }.clone());
    };
    let mut out = String::from("FF");
    for shift in [16, 8, 0] {
        let l = ((u >> shift) & 255u32) as f64;
        let h = ((v >> shift) & 255u32) as f64;
        out += &format!("{:02X}", (l + (h - l) * t).round() as u8);
    }
    Some(StyleColor::Rgb(out))
}
fn cell_is(
    wb: &XlsxWorkbook,
    s: &SheetInfo,
    r: &ConditionalFormatRule,
    c: CellCoord,
    v: &CellValue,
) -> bool {
    let get = |i: usize| {
        scalar(
            wb,
            s,
            &shift_formula(r.formulas.get(i)?.as_str(), origin(&r.ranges), c),
            &[],
            &Values::new(),
        )
        .ok()
    };
    let (Some(op), Some(a)) = (
        r.operator.and_then(|o| ValidationOp::parse(o.token())),
        get(0),
    ) else {
        return false;
    };
    let b = get(1);
    if let (Some(x), Some(y)) = (number(v), number(&a)) {
        compare(op, x, y, b.as_ref().and_then(number))
    } else {
        compare(
            op,
            display(v).to_lowercase(),
            display(&a).to_lowercase(),
            b.map(|v| display(&v).to_lowercase()),
        )
    }
}

/// Evaluate stored cells in sheet-wide priority order. Formula predicates are
/// skipped when calc is disabled. One engine invocation covers all areas.
pub fn evaluate_conditional_formats(
    wb: &XlsxWorkbook,
    sheet_id: u32,
) -> Result<BTreeMap<CellCoord, EvaluatedCf>> {
    use CfRuleKind::*;
    let s = sheet(wb, sheet_id)?;
    let d = &wb.parsed[&s.part_path];
    if !d.has_cf {
        return Ok(BTreeMap::new());
    }
    let mut rules = read_cf(wb, s, &wb.package.read_part_xml_utf8(&s.part_path)?, false)?;
    if rules.is_empty() {
        return Ok(BTreeMap::new());
    }
    rules.sort_by_key(|r| r.priority);
    if let Some(&a) = rules.iter().flat_map(|r| &r.ranges).find(|a| !a.is_valid()) {
        return Err(XlsxError::InvalidAddress(range_text(a)));
    }
    let mut grid = wb.read_sheet(&s.name)?;
    let mut fs = vec![];
    let mut hits = Vec::new();
    let mut seen = BTreeSet::new();
    for (i, r) in rules.iter().enumerate() {
        let Some(f) =
            (r.formulas.first()).filter(|_| cfg!(feature = "calc") && r.kind == Expression)
        else {
            continue;
        };
        let from = origin(&r.ranges);
        for &area in &r.ranges {
            let whole = (area.start.row == 1 && area.end.row == CellCoord::MAX_ROW)
                || (area.start.col == 1 && area.end.col == CellCoord::MAX_COL);
            let small = !whole && area.cell_count() <= MAX_CF_EVAL_CELLS;
            // A huge area is tested only where cells are stored.
            let cells: Vec<_> = if small {
                (area.start.row..=area.end.row)
                    .flat_map(|row| {
                        (area.start.col..=area.end.col).map(move |col| CellCoord { row, col })
                    })
                    .collect()
            } else {
                d.cells_in(area).map(|c| c.coord).collect()
            };
            let fresh: Vec<_> = cells.into_iter().filter(|&c| seen.insert((i, c))).collect();
            check_cf_cells(seen.len() as u64)?;
            if small && fresh.len() as u64 == area.cell_count() {
                hits.push(i);
                fs.push((area, predicate(f, from, area.start)));
                continue;
            }
            let mut runs: Vec<CellRange> = vec![];
            for c in fresh {
                match runs.last_mut() {
                    Some(r) if r.end.row == c.row && r.end.col + 1 == c.col => r.end.col = c.col,
                    _ => runs.push(CellRange::single(c)),
                }
            }
            for run in runs {
                hits.push(i);
                fs.push((run, predicate(f, from, run.start)));
            }
        }
    }
    let w = WorkingParts::new(&wb.package);
    // Formula thresholds take one engine pass; one IronCalc cannot compute skips its rule.
    let cfvo: BTreeSet<_> = (rules.iter().flat_map(|r| &r.thresholds))
        .filter(|t| cfg!(feature = "calc") && t.kind == CfValueType::Formula)
        .filter_map(|t| Some(raw(t.value.as_deref()?).to_owned()))
        .collect();
    let cfvo: Values = (engine(wb, &w, s, &[], cfvo.into_iter().collect(), &mut None)?.into_iter())
        .filter_map(|(f, v)| Some((f, v.ok()?)))
        .collect();
    let matches: BTreeSet<_> = predicates(wb, &w, sheet_id, &[], &fs, &mut None)?
        .into_iter()
        .filter_map(|((i, c), yes)| yes.then_some((hits[i], c)))
        .collect();
    for &(_, c) in &matches {
        grid.cells.entry((c.row, c.col)).or_insert_with(|| {
            let style_index = d.effective_style(c, None);
            CellData {
                coord: c,
                value: CellValue::Empty,
                display: String::new(),
                formula: None,
                formula_hidden: false,
                style_index,
                num_fmt: wb.styles.num_fmt(style_index),
            }
        });
    }
    let mut winners =
        BTreeMap::<CellCoord, Vec<(usize, Option<StyleColor>, Option<(f64, f64)>)>>::new();
    let mut stopped = BTreeSet::new();
    for (i, r) in rules.iter().enumerate() {
        // Each stored cell once, even where a rule's ranges overlap.
        let cells = || {
            r.ranges.iter().enumerate().flat_map(|(k, &a)| {
                (grid
                    .cells
                    .range((a.start.row, a.start.col)..=(a.end.row, a.end.col)))
                .map(|(_, v)| v)
                .filter(move |v| {
                    contains(a, v.coord) && !r.ranges[..k].iter().any(|&b| contains(b, v.coord))
                })
            })
        };
        let mut counts = BTreeMap::new();
        if matches!(r.kind, UniqueValues | DuplicateValues) {
            for v in cells() {
                *counts.entry(display(&v.value).to_lowercase()).or_insert(0) += 1;
            }
        }
        let mut stops = vec![];
        if matches!(r.kind, ColorScale | DataBar) {
            let mut values: Vec<_> = cells().filter_map(|v| number(&v.value)).collect();
            values.sort_by(f64::total_cmp);
            let Some(bounds) = r
                .thresholds
                .iter()
                .map(|t| threshold(t, &values, &cfvo))
                .collect::<Option<Vec<_>>>()
            else {
                continue;
            };
            stops = bounds;
            if !(2..=3).contains(&stops.len()) {
                continue;
            }
        }
        for cell in cells() {
            let c = cell.coord;
            if stopped.contains(&c) {
                continue;
            }
            let v = &cell.value;
            let mut fill = None;
            let mut bar = None;
            let yes = match r.kind {
                Expression => matches.contains(&(i, c)),
                CellIs => cell_is(wb, s, r, c, v),
                DuplicateValues | UniqueValues => {
                    *v != CellValue::Empty
                        && (counts[&display(v).to_lowercase()] > 1) == (r.kind == DuplicateValues)
                }
                ColorScale => {
                    fill = number(v).and_then(|n| interpolate(&r.colors, &stops, n));
                    fill.is_some()
                }
                DataBar => {
                    let Some(n) = number(v) else { continue };
                    let (lo, hi) = (stops[0], stops[1]);
                    let width = hi - lo;
                    bar = Some(if width > 0. && width.is_finite() {
                        let axis = (-lo / width).clamp(0., 1.);
                        (((n - lo) / width).clamp(0., 1.) - axis, axis)
                    } else {
                        (0., 0.)
                    });
                    true
                }
            };
            if yes {
                winners.entry(c).or_default().push((i, fill, bar));
                if r.stop_if_true {
                    stopped.insert(c);
                }
            }
        }
    }
    let mut result = BTreeMap::new();
    let mut bases = BTreeMap::new();
    for (c, layers) in winners {
        let key = grid.cells[&(c.row, c.col)].style_index;
        bases.entry(key).or_insert_with(|| wb.style_at(key));
        let mut out = EvaluatedCf {
            style: bases[&key].clone(),
            show_value: true,
            ..Default::default()
        };
        // Apply weaker rules first: a stronger rule replaces only attributes it supplies.
        for (i, fill, bar) in layers.into_iter().rev() {
            let r = &rules[i];
            if let Some(d) = &r.dxf {
                overlay(&mut out.style, d);
            }
            if fill.is_some() {
                out.style.fill.pattern = Some("solid".into());
                out.style.fill.fg_color = fill;
            }
            if let Some((fraction, axis)) = bar {
                out.bar_fraction = Some(fraction);
                out.axis = Some(axis);
                out.bar_color = r
                    .colors
                    .get(usize::from(fraction < 0.))
                    .or(r.colors.first())
                    .cloned();
                out.axis_color = r.colors.get(2).cloned();
                out.show_value = r.show_value;
            }
        }
        result.insert(c, out);
    }
    Ok(result)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::reader::{MAIN, STYLES};
    use ValidationResult::*;
    const PATH: &str = "xl/worksheets/sheet1.xml";
    const DATA: &str = r#"<row r="1"><c r="A1"><v>-10</v></c><c r="B1"><v>5</v></c></row>
        <row r="2"><c r="A2"><v>0</v></c><c r="B2"><v>5</v></c></row>
        <row r="3"><c r="A3"><v>10</v></c><c r="B3"><v>7</v></c></row>"#;
    fn at(a: &str) -> CellCoord {
        CellCoord::from_a1(a).unwrap()
    }
    fn range(a: &str) -> CellRange {
        CellRange::parse(a).unwrap()
    }
    fn rgb(s: &str) -> StyleColor {
        StyleColor::Rgb(s.to_owned())
    }
    fn reopen(w: &WorkingParts) -> XlsxWorkbook {
        let mut patch = bitefoundry_opc::PackagePatch::default();
        for (path, b) in &w.parts {
            match b {
                Some(bytes) if w.package.has_part(path) => patch.replace(path, bytes.clone()),
                Some(bytes) => patch.add(path, bytes.clone()),
                None => patch.remove(path),
            };
        }
        XlsxWorkbook::from_bytes(
            w.package.save_patched_to_bytes(&patch).unwrap(),
            Default::default(),
        )
        .unwrap()
    }
    fn fixture(rows: &str, body: &str, dxfs: &str) -> XlsxWorkbook {
        let wb = XlsxWorkbook::create_blank().unwrap();
        let mut w = WorkingParts::new(&wb.package);
        w.put(PATH,format!(r#"<worksheet xmlns="{MAIN}" xmlns:v="urn:vendor"><sheetData>{rows}</sheetData>{body}</worksheet>"#));
        w.put(
            STYLES,
            styles::blank_styles().replace(
                "</styleSheet>",
                &format!(r#"<dxfs count="0">{dxfs}</dxfs><tableStyles/><extLst/></styleSheet>"#),
            ),
        );
        reopen(&w)
    }

    #[test]
    fn dxf_semantics_unknown_attributes_and_indices() {
        let dxfs = r#"<dxf><font><i/></font></dxf><dxf custom="1"><font><b val="0"/><i/></font></dxf><dxf><font><i/><b val="false"/></font></dxf>"#;
        let wb = fixture("", "", dxfs);
        let mut w = WorkingParts::new(&wb.package);
        let mut d = wb.styles.dxf_style(1).unwrap();
        assert_eq!(d.font.as_ref().unwrap().bold, Some(false));
        assert_eq!(wb.styles.dxf_style(0).unwrap().font.unwrap().bold, None);
        assert_eq!(styles::ensure_dxf(&mut w, &wb, &d).unwrap(), 2);
        let theme = StyleColor::Theme {
            theme: 3,
            tint: Some(-0.25),
        };
        d.font.as_mut().unwrap().color = Some(theme.clone());
        d.font.as_mut().unwrap().underline = Some(false);
        d.font.as_mut().unwrap().strike = Some(true);
        d.num_fmt = Some("0.0000 & \"kg\"".into());
        d.fill = Some(FillStyle {
            pattern: Some("solid".into()),
            fg_color: Some(theme),
            bg_color: Some(StyleColor::Indexed(4)),
        });
        d.border = Some(BorderStyle {
            top: BorderEdge {
                style: BorderLineStyle::Double,
                color: Some(rgb("FF007700")),
            },
            ..Default::default()
        });
        for _ in 0..2 {
            assert_eq!(styles::ensure_dxf(&mut w, &wb, &d).unwrap(), 3);
        }
        let x = w.xml(STYLES).unwrap();
        assert!(x.contains(dxfs) && x.contains(r#"<dxfs count="4">"#));
        assert_eq!(reopen(&w).styles.dxf_style(3), Some(d.clone()));
        d.font.as_mut().unwrap().color = Some(StyleColor::Theme {
            theme: 3,
            tint: Some(0.25),
        });
        assert_eq!(styles::ensure_dxf(&mut w, &wb, &d).unwrap(), 4);
    }
    #[test]
    fn missing_styles_bootstrap_and_schema_order() {
        let wb = XlsxWorkbook::create_blank().unwrap();
        let mut w = WorkingParts::new(&wb.package);
        let rp = "xl/_rels/workbook.xml.rels";
        w.put(
            rp,
            bitefoundry_opc::remove_relationship_by_id(w.xml(rp).unwrap().as_bytes(), "rId2")
                .unwrap()
                .unwrap(),
        );
        let ct = "[Content_Types].xml";
        w.put(
            ct,
            bitefoundry_opc::remove_content_type_override(w.xml(ct).unwrap().as_bytes(), STYLES)
                .unwrap()
                .unwrap(),
        );
        w.remove(STYLES);
        let d = DxfStyle::default();
        assert_eq!(styles::ensure_dxf(&mut w, &wb, &d).unwrap(), 0);
        assert_eq!(reopen(&w).styles.dxf_style(0), Some(d.clone()));
        assert!(w.xml(ct).unwrap().contains("/xl/styles.xml"));
        w.put(
            STYLES,
            styles::blank_styles().replace(
                "</styleSheet>",
                "<tableStyles/><colors/><extLst/></styleSheet>",
            ),
        );
        styles::ensure_dxf(&mut w, &wb, &d).unwrap();
        assert!(w
            .xml(STYLES)
            .unwrap()
            .contains("</dxfs><tableStyles/><colors/><extLst/>"));
    }
    #[test]
    fn repeated_blocks_append_reorder_update_delete_and_invalid_input() {
        let first = r#"<conditionalFormatting sqref="A1:A3"><cfRule type="expression" priority="7" v:data="1"><formula>A1&gt;0</formula><extLst><v:extra/></extLst></cfRule><cfRule type="uniqueValues" priority="9"/></conditionalFormatting>"#;
        let wb = fixture(
            DATA,
            &format!("{first}<v:conditionalFormatting/><dataValidations/>"),
            "",
        );
        let mut w = WorkingParts::new(&wb.package);
        let mut rule = wb.conditional_formats(1).unwrap().remove(0);
        rule.id.clear();
        rule.ranges = vec![range("B1:B3")];
        rule.dxf = Some(Box::new(DxfStyle {
            font: Some(DxfFont {
                bold: Some(true),
                ..Default::default()
            }),
            ..Default::default()
        }));
        let upsert = |rule| RuleEdit::Upsert { sheet_id: 1, rule };
        let change = apply_rule_edit(&mut w, &wb, &upsert(rule.clone())).unwrap();
        assert_eq!(change[0].id, "cf:3");
        let x = w.xml(PATH).unwrap();
        assert!(x.contains(first) && x.contains("</conditionalFormatting><conditionalFormatting"));
        let rules = reopen(&w).conditional_formats(1).unwrap();
        assert_eq!(rules[2].dxf, rule.dxf);
        apply_rule_edit(
            &mut w,
            &wb,
            &RuleEdit::Reorder {
                sheet_id: 1,
                ids: rules.iter().rev().map(|r| r.id.clone()).collect(),
            },
        )
        .unwrap();
        let mut rules = reopen(&w).conditional_formats(1).unwrap();
        assert_eq!(
            rules.iter().map(|r| r.priority).collect::<Vec<_>>(),
            [9, 8, 7]
        );
        rules[0].formulas = vec!["A1<8".into()];
        apply_rule_edit(&mut w, &wb, &upsert(rules.remove(0))).unwrap();
        let x = w.xml(PATH).unwrap();
        assert!(x.contains("A1&lt;8") && x.contains("v:data=\"1\"") && x.contains("<v:extra/>"));
        apply_rule_edit(
            &mut w,
            &wb,
            &RuleEdit::Delete {
                sheet_id: 1,
                id: "cf:2".into(),
            },
        )
        .unwrap();
        assert_eq!(reopen(&w).conditional_formats(1).unwrap().len(), 2);
        rule.formulas = vec!["\0".into()];
        assert!(matches!(
            apply_rule_edit(&mut w, &wb, &upsert(rule.clone())),
            Err(XlsxError::InvalidXmlChar { .. })
        ));
        rule.ranges[0].start.row = 0;
        assert!(matches!(
            apply_rule_edit(&mut w, &wb, &upsert(rule)),
            Err(XlsxError::InvalidAddress(_))
        ));
    }
    #[test]
    fn clear_rebases_only_surviving_cf_formulas() {
        let x = format!(
            r#"<worksheet xmlns="{MAIN}"><conditionalFormatting sqref="D4:D8 B10:D10"><cfRule><formula>B4&lt;$D4</formula><formula>$A$1+B$2</formula></cfRule></conditionalFormatting><conditionalFormatting sqref="B1"><cfRule><formula>B1</formula></cfRule></conditionalFormatting></worksheet>"#
        );
        let (y, _) =
            styles::subtract_range_from_conditional_formatting(&x, range("D4:D8"), false).unwrap();
        assert!(
            y.contains("B10&lt;$D10")
                && y.contains("$A$1+B$2")
                && y.contains("<formula>B1</formula>")
        );
        let (y, _) =
            styles::subtract_range_from_conditional_formatting(&x, range("B10:D10"), false)
                .unwrap();
        assert!(y.contains("D4&lt;$D4") && y.contains("$A$1+D$2"));
    }
    #[test]
    fn cell_is_operators_cover_boundaries_and_relative_references() {
        let wb = fixture(
            DATA,
            r#"<conditionalFormatting sqref="A1:A3"><cfRule type="cellIs" operator="equal" priority="1"><formula>0</formula><formula>10</formula></cfRule></conditionalFormatting>"#,
            "",
        );
        let mut r = wb.conditional_formats(1).unwrap().remove(0);
        let s = sheet(&wb, 1).unwrap();
        use CfOperator::*;
        for (op, expected) in [
            (Between, [false, true, true]),
            (NotBetween, [true, false, false]),
            (Equal, [false, true, false]),
            (NotEqual, [true, false, true]),
            (LessThan, [true, false, false]),
            (LessThanOrEqual, [true, true, false]),
            (GreaterThan, [false, false, true]),
            (GreaterThanOrEqual, [false, true, true]),
        ] {
            r.operator = Some(op);
            let got = ["A1", "A2", "A3"].map(|a| {
                cell_is(
                    &wb,
                    s,
                    &r,
                    at(a),
                    &wb.get_cell(&s.name, at(a)).unwrap().value,
                )
            });
            assert_eq!(got, expected, "{op:?}");
        }
        r.operator = Some(Equal);
        r.formulas = vec!["$B1".into()];
        assert!(cell_is(&wb, s, &r, at("A3"), &CellValue::Number(7.)));
    }
    #[test]
    fn batch_reads_staged_rules_and_recalculated_cells() {
        let wb = XlsxWorkbook::create_blank().unwrap();
        let mut w = WorkingParts::new(&wb.package);
        let xml = format!(
            r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1"><c r="A1"><f>1+1</f><v>2</v></c><c r="B1"><v>3</v></c></row></sheetData>
            <dataValidations count="1"><dataValidation type="whole" operator="greaterThan" sqref="A1" allowBlank="1"><formula1>$B$1</formula1></dataValidation></dataValidations></worksheet>"#
        );
        let edits = [(2, 1, at("B1")), (7, 1, at("A1"))];
        w.put(PATH, xml.clone());
        let staged = reader::read_working(&wb.package, &w).unwrap();
        assert!(
            matches!(validate_batch(&w,&staged,&edits).map_err(XlsxError::from),Err(XlsxError::ValidationFailed{index:7,coord,..})if coord=="A1")
        );
        w.put(PATH, xml.replace("<v>3</v>", "<v>1</v>"));
        let staged = reader::read_working(&wb.package, &w).unwrap();
        assert!(validate_batch(&w, &staged, &edits).unwrap().is_empty());
        assert_eq!(
            wb.get_cell("Sheet1", at("A1")).unwrap().value,
            CellValue::Empty
        );
    }
    #[test]
    fn strict_prefixed_sheet_ignores_foreign_rules_and_keeps_bom() {
        let wb = XlsxWorkbook::create_blank().unwrap();
        let mut w = WorkingParts::new(&wb.package);
        let x = format!(
            r#"{bom}<s:worksheet xmlns:s="{}" xmlns:q="urn:vendor"><s:sheetData/><q:conditionalFormatting sqref="Z1"><q:cfRule type="uniqueValues"/></q:conditionalFormatting>
          <s:conditionalFormatting sqref="B1"><s:cfRule type="expression" priority="1"><s:formula>B1=1</s:formula></s:cfRule></s:conditionalFormatting><s:extLst/></s:worksheet>"#,
            reader::STRICT,
            bom = '\u{feff}'
        );
        w.put(PATH, x);
        let wb = reopen(&w);
        let rules = wb.conditional_formats(1).unwrap();
        assert_eq!(rules.len(), 1);
        let mut r = rules[0].clone();
        r.id.clear();
        r.ranges = vec![range("C1")];
        r.priority = 2;
        apply_rule_edit(
            &mut w,
            &wb,
            &RuleEdit::Upsert {
                sheet_id: 1,
                rule: r,
            },
        )
        .unwrap();
        let out = w.xml(PATH).unwrap();
        assert!(out.starts_with('\u{feff}'));
        assert!(out.contains("<q:cfRule") && out.contains("</s:conditionalFormatting><s:extLst/>"));
        assert_eq!(reopen(&w).conditional_formats(1).unwrap().len(), 2);
    }
    #[test]
    fn dxf_fills_distinguish_omitted_and_none_patterns() {
        let solid = |c| FillStyle {
            pattern: Some("solid".into()),
            fg_color: Some(rgb(c)),
            bg_color: None,
        };
        let wb = fixture(
            DATA,
            r#"<conditionalFormatting sqref="B1:B3"><cfRule type="cellIs" operator="equal" priority="1" dxfId="0"><formula>5</formula></cfRule><cfRule type="cellIs" operator="equal" priority="2" dxfId="1"><formula>7</formula></cfRule></conditionalFormatting>"#,
            r#"<dxf><fill><patternFill><bgColor rgb="FFFF0000"/></patternFill></fill></dxf><dxf><fill><patternFill patternType="none"/></fill></dxf>"#,
        );
        let out = evaluate_conditional_formats(&wb, 1).unwrap();
        assert_eq!(out[&at("B1")].style.fill, solid("FFFF0000"));
        assert_eq!(out[&at("B3")].style.fill.pattern.as_deref(), Some("none"));
        // A bgColor-only DXF replaces the cell's own fgColor instead of letting it show.
        let cell = FillStyle {
            pattern: Some("solid".into()),
            fg_color: Some(rgb("FF00FF00")),
            bg_color: Some(rgb("FF0000FF")),
        };
        let fill = |pattern: Option<&str>, fg: Option<&str>, bg: Option<&str>| {
            let mut style = ResolvedStyle {
                fill: cell.clone(),
                ..Default::default()
            };
            let d = DxfStyle {
                fill: Some(FillStyle {
                    pattern: pattern.map(Into::into),
                    fg_color: fg.map(rgb),
                    bg_color: bg.map(rgb),
                }),
                ..Default::default()
            };
            overlay(&mut style, &d);
            style.fill
        };
        assert_eq!(fill(None, None, Some("FFFF0000")), solid("FFFF0000"));
        assert_eq!(
            fill(Some("solid"), None, Some("FFFF0000")),
            solid("FFFF0000")
        );
        assert_eq!(fill(None, Some("FF112233"), None), solid("FF112233"));
        assert_eq!(fill(None, None, None), cell);
        assert_eq!(fill(Some("none"), None, None).fg_color, None);
        let gray = fill(Some("gray125"), Some("FF112233"), None);
        assert_eq!(gray.pattern.as_deref(), Some("gray125"));
        assert_eq!(gray.bg_color, Some(rgb("FF0000FF")));
    }
    #[test]
    fn sheet_priority_merges_properties_until_stop() {
        let wb = fixture(
            DATA,
            r#"<conditionalFormatting sqref="B1:B3">
        <cfRule type="cellIs" operator="greaterThan" priority="3" dxfId="2"><formula>1</formula></cfRule>
        <cfRule type="duplicateValues" priority="2" stopIfTrue="1" dxfId="1"/>
        <cfRule type="uniqueValues" priority="4" dxfId="1"/></conditionalFormatting>
        <conditionalFormatting sqref="B1:B3"><cfRule type="cellIs" operator="between" priority="1" dxfId="0"><formula>4</formula><formula>6</formula></cfRule></conditionalFormatting>"#,
            r#"<dxf><font><b val="0"/></font><fill><patternFill><fgColor rgb="FF112233"/></patternFill></fill></dxf>
        <dxf><font><b/><i/></font><fill><patternFill patternType="solid"/></fill><border><left style="thin"/></border></dxf>
        <dxf><font><strike/></font><numFmt numFmtId="2" formatCode="0.00"/></dxf>"#,
        );
        let out = evaluate_conditional_formats(&wb, 1).unwrap();
        let a = &out[&at("B1")].style;
        assert!(!a.font.bold && a.font.italic && !a.font.strike);
        assert_eq!(a.fill.fg_color, Some(rgb("FF112233")));
        assert_eq!(a.fill.pattern.as_deref(), Some("solid"));
        assert_eq!(a.border.left.style, BorderLineStyle::Thin);
        let b = &out[&at("B3")].style;
        assert!(b.font.bold && b.font.strike);
        assert_eq!(b.num_fmt.as_deref(), Some("0.00"));
    }
    #[test]
    fn extended_bar_colors_roundtrip_and_delete_only_matching_link() {
        let wb = fixture(
            DATA,
            r#"<conditionalFormatting sqref="A1:A3"><cfRule type="dataBar" priority="1"><dataBar v:custom="retain"><cfvo type="min"/><cfvo type="max"/><color rgb="FF008800"/><v:tail/></dataBar></cfRule></conditionalFormatting><extLst><ext uri="other"><v:keep/></ext></extLst>"#,
            "",
        );
        let mut w = WorkingParts::new(&wb.package);
        let mut rule = wb.conditional_formats(1).unwrap().remove(0);
        rule.colors.extend([rgb("FFFF0000"), rgb("FF000000")]);
        for i in 1..=2 {
            rule.priority = i;
            apply_rule_edit(
                &mut w,
                &wb,
                &RuleEdit::Upsert {
                    sheet_id: 1,
                    rule: rule.clone(),
                },
            )
            .unwrap();
            let out = reopen(&w);
            let xml = w.xml(PATH).unwrap();
            assert!(xml.contains(r#"v:custom="retain""#) && xml.contains("<v:tail/>"));
            assert_eq!(out.conditional_formats(1).unwrap()[0].colors, rule.colors);
            let result = evaluate_conditional_formats(&out, 1).unwrap();
            let a = &result[&at("A1")];
            assert_eq!(a.bar_color, Some(rgb("FFFF0000")));
            assert_eq!(a.axis_color, Some(rgb("FF000000")));
            assert_eq!(a.axis, Some(0.5));
            rule.colors[0] = rgb("FF550000");
        }
        apply_rule_edit(
            &mut w,
            &wb,
            &RuleEdit::Delete {
                sheet_id: 1,
                id: rule.id,
            },
        )
        .unwrap();
        let x = w.xml(PATH).unwrap();
        assert!(x.contains("<v:keep/>") && !x.contains("x14:cfRule"));
    }
    #[test]
    fn data_bars_and_scales() {
        let wb = fixture(
            DATA,
            r#"<conditionalFormatting sqref="A1:A3">
        <cfRule type="dataBar" priority="1"><dataBar showValue="0"><cfvo type="min"/><cfvo type="max"/><color rgb="FF008800"/></dataBar></cfRule>
        <cfRule type="colorScale" priority="2"><colorScale><cfvo type="percent" val="0"/><cfvo type="num" val="10"/><color rgb="FF000000"/><color rgb="FFFFFFFF"/></colorScale></cfRule>
        </conditionalFormatting><conditionalFormatting sqref="B1:B2">
        <cfRule type="dataBar" priority="3"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF008800"/></dataBar></cfRule>
        </conditionalFormatting><conditionalFormatting sqref="B1:B3">
        <cfRule type="colorScale" priority="4"><colorScale><cfvo type="min"/><cfvo type="percentile" val="75"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/><color rgb="FF0000FF"/></colorScale></cfRule></conditionalFormatting>"#,
            "",
        );
        let out = evaluate_conditional_formats(&wb, 1).unwrap();
        assert_eq!(out[&at("A1")].bar_fraction, Some(-0.5));
        assert_eq!(out[&at("A3")].bar_fraction, Some(0.5));
        assert!(!out[&at("A1")].show_value);
        assert_eq!(out[&at("B1")].bar_fraction, Some(0.0));
        assert_eq!(out[&at("A2")].style.fill.fg_color, Some(rgb("FF808080")));
        assert_eq!(out[&at("B3")].style.fill.fg_color, Some(rgb("FF0000FF")));
        let r = &wb.conditional_formats(1).unwrap()[3];
        assert_eq!(
            threshold(&r.thresholds[1], &[5., 5., 7.], &Values::new()),
            Some(6.)
        );
        assert_eq!(
            interpolate(&r.colors, &[5., 6., 7.], 5.5),
            Some(rgb("FF808000"))
        );
    }
    #[test]
    fn expressions_use_bounding_origin_or_skip_without_calc() {
        let wb = fixture(
            DATA,
            r#"<conditionalFormatting sqref="B1:B2 A3"><cfRule type="expression" priority="1"><formula>AND(A1=5,ROW()=2)</formula></cfRule></conditionalFormatting><conditionalFormatting sqref="A1"><cfRule type="uniqueValues" priority="2"/></conditionalFormatting><conditionalFormatting sqref="C4"><cfRule type="expression" priority="3"><formula>ROW()=4</formula></cfRule></conditionalFormatting>"#,
            "",
        );
        let out = evaluate_conditional_formats(&wb, 1).unwrap();
        assert_eq!(out.contains_key(&at("B2")), cfg!(feature = "calc"));
        assert_eq!(out.contains_key(&at("C4")), cfg!(feature = "calc"));
        assert!(!out.contains_key(&at("B1")) && out.contains_key(&at("A1")));
    }

    #[test]
    fn validation_patch_roundtrip_preserves_foreign_markup() {
        let wb = fixture(
            "",
            r#"<dataValidations count="1" v:attr="keep"><dataValidation v:keep="1" sqref="C1" type="list" showDropDown="1" promptTitle="p" prompt="a &amp; b" showInputMessage="1" showErrorMessage="1" errorTitle="oops" error="try" errorStyle="warning"><formula1>"A,B,C"</formula1><v:keep/></dataValidation></dataValidations><extLst/>"#,
            "",
        );
        let mut r = wb.data_validations(1).unwrap().remove(0);
        assert!(!r.show_dropdown && r.show_input_message && r.show_error_message);
        assert_eq!(r.prompt.as_deref(), Some("a & b"));
        assert_eq!(resolve_list_options(&wb, 1, &r).unwrap(), ["A", "B", "C"]);
        let mut w = WorkingParts::new(&wb.package);
        let upsert = |rule| ValidationEdit::Upsert { sheet_id: 1, rule };
        r.prompt = Some("<hello> & \"world\"".into());
        apply_validation_edit(&mut w, &wb, &upsert(r.clone())).unwrap();
        assert_eq!(reopen(&w).data_validations(1).unwrap(), [r.clone()]);
        r.id.clear();
        r.ranges = vec![range("A1")];
        apply_validation_edit(&mut w, &wb, &upsert(r.clone())).unwrap();
        let x = w.xml(PATH).unwrap();
        assert!(
            x.contains("count=\"2\"") && x.contains("<v:keep/>") && x.contains("v:attr=\"keep\"")
        );
        for id in ["dv:2", "dv:1"] {
            apply_validation_edit(
                &mut w,
                &wb,
                &ValidationEdit::Delete {
                    sheet_id: 1,
                    id: id.into(),
                },
            )
            .unwrap();
        }
        assert!(!w.xml(PATH).unwrap().contains("dataValidations"));
        apply_validation_edit(&mut w, &wb, &upsert(r)).unwrap();
        assert_eq!(reopen(&w).data_validations(1).unwrap().len(), 1);
    }
    #[test]
    fn list_ranges_across_sheets_local_first_names_and_overrides() {
        let wb = fixture(
            DATA,
            r#"<dataValidations><dataValidation type="list" sqref="D1"><formula1>=StatusList</formula1></dataValidation></dataValidations>"#,
            "",
        );
        let mut w = WorkingParts::new(&wb.package);
        w.apply(
            &XlsxEdit::Sheet(SheetEdit::Add {
                name: "Other Tab".into(),
                after_sheet_id: None,
                sheet_id: Some(7),
            }),
            1,
            Default::default(),
        )
        .unwrap();
        let new = reopen(&w);
        w.put(
            &sheet(&new, 7).unwrap().part_path,
            format!(r#"<worksheet xmlns="{MAIN}"><sheetData>{DATA}</sheetData></worksheet>"#),
        );
        let book = &wb.workbook_part;
        w.put(book,w.xml(book).unwrap().replace("</workbook>",r#"<definedNames><definedName name="StatusList">Sheet1!$A$1:$A$3</definedName><definedName name="statuslist" localSheetId="0">'Other Tab'!$B$1:$B$3</definedName></definedNames></workbook>"#));
        let wb = reopen(&w);
        let mut r = wb.data_validations(1).unwrap().remove(0);
        assert_eq!(resolve_list_options(&wb, 1, &r).unwrap(), ["5", "5", "7"]);
        assert_eq!(
            resolve_list_options(&wb, 7, &r).unwrap(),
            ["-10", "0", "10"]
        );
        assert_eq!(
            validate_cell_value(
                &wb,
                1,
                at("D1"),
                &CellValue::Number(8.),
                &[(7, at("B1"), EditValue::Number(8.))]
            )
            .unwrap(),
            Valid
        );
        r.formula1 = Some("=$A$1:$A$3".into());
        assert_eq!(
            resolve_list_options(&wb, 1, &r).unwrap(),
            ["-10", "0", "10"]
        );
        r.formula1 = Some("'Other Tab'!$B$2:$B$3".into());
        assert_eq!(resolve_list_options(&wb, 1, &r).unwrap(), ["5", "7"]);
    }
    #[test]
    fn dates_use_workbook_serials_including_fake_leap_day() {
        for serial in [59, 60, 61, 0] {
            let mut wb = fixture(
                "",
                &format!(
                    r#"<dataValidations><dataValidation type="date" operator="equal" sqref="A1"><formula1>{serial}</formula1></dataValidation></dataValidations>"#
                ),
                "",
            );
            wb.info.date1904 = serial == 0;
            let check =
                |n| validate_cell_value(&wb, 1, at("A1"), &CellValue::Number(n), &[]).unwrap();
            assert_eq!(check(serial as f64), Valid);
            assert!(matches!(check(serial as f64 + 1.), Stop { .. }));
        }
    }
    #[test]
    fn static_validation_kinds_and_batch_alerts() {
        let wb = fixture(
            DATA,
            r#"<dataValidations>
            <dataValidation type="whole" sqref="A1" allowBlank="1" operator="greaterThan" errorTitle="positive" error="use &gt; 0"><formula1>0</formula1></dataValidation>
            <dataValidation type="decimal" sqref="A2" errorStyle="information"><formula1>1</formula1><formula2>2</formula2></dataValidation>
            <dataValidation type="time" sqref="A3" errorStyle="warning"><formula1>0</formula1><formula2>1</formula2></dataValidation>
            <dataValidation type="textLength" sqref="B1" operator="notBetween"><formula1>2</formula1><formula2>4</formula2></dataValidation>
            <dataValidation sqref="C1"/></dataValidations>"#,
            "",
        );
        let check = |c, v| validate_cell_value(&wb, 1, at(c), &v, &[]).unwrap();
        use CellValue::*;
        assert_eq!(check("A1", Empty), Valid);
        assert!(matches!(check("A1", Number(1.2)), Stop { .. }));
        assert!(matches!(check("A1", Text(String::new())), Stop { .. }));
        assert_eq!(check("A2", Number(1.2)), Valid);
        assert!(matches!(check("A2", Number(9.)), Info { .. }));
        assert_eq!(check("A3", Number(0.5)), Valid);
        assert!(matches!(check("A3", Number(1.)), Warning { .. }));
        assert!(matches!(check("B1", Text("문자열".into())), Stop { .. }));
        assert_eq!(check("C1", Empty), Valid);
        let w = WorkingParts::new(&wb.package);
        let mut edits = vec![(2, 1, at("A2")), (3, 1, at("A3"))];
        assert!(matches!(
            validate_batch(&w, &wb, &edits).unwrap().as_slice(),
            [
                ValidationNotice {
                    index: 2,
                    result: Info { .. },
                    ..
                },
                ValidationNotice {
                    index: 3,
                    result: Warning { .. },
                    ..
                }
            ]
        ));
        edits.push((5, 1, at("A1")));
        assert!(
            matches!(validate_batch(&w,&wb,&edits).map_err(XlsxError::from),Err(XlsxError::ValidationFailed{index:5,title:Some(t),message,coord,..}) if t=="positive"&&message=="use > 0"&&coord=="A1")
        );
    }
    #[test]
    fn custom_validates_candidate_and_other_edits_at_target() {
        let wb = fixture(
            DATA,
            r#"<dataValidations><dataValidation sqref="B1:B3" type="custom"><formula1>AND(B1&gt;0,B1&lt;$A1,ROW()=2)</formula1></dataValidation></dataValidations>"#,
            "",
        );
        let check = |n| {
            validate_cell_value(
                &wb,
                1,
                at("B2"),
                &CellValue::Number(n),
                &[(1, at("A2"), EditValue::Number(4.))],
            )
        };
        #[cfg(feature = "calc")]
        {
            assert_eq!(check(3.).unwrap(), Valid);
            assert!(matches!(check(5.).unwrap(), Stop { .. }));
        }
        #[cfg(not(feature = "calc"))]
        assert!(matches!(check(3.), Err(XlsxError::CalcUnavailable)));
    }
    #[test]
    fn protected_formula_fields_are_redacted() {
        let wb = fixture(
            r#"<row r="1"><c r="B1" s="1"><f>42</f><v>42</v></c></row>"#,
            r#"<sheetProtection sheet="1"/><conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>B1=42</formula></cfRule></conditionalFormatting><dataValidations><dataValidation sqref="B1" type="custom"><formula1>TRUE</formula1></dataValidation></dataValidations>"#,
            "",
        );
        let mut w = WorkingParts::new(&wb.package);
        w.put(
            STYLES,
            w.xml(STYLES).unwrap().replace(
                "</cellXfs>",
                r#"<xf><protection hidden="1"/></xf></cellXfs>"#,
            ),
        );
        let wb = reopen(&w);
        assert!(wb.conditional_formats(1).unwrap()[0].formulas.is_empty());
        assert_eq!(wb.data_validations(1).unwrap()[0].formula1, None);
    }
    #[test]
    fn reorder_trades_slots_around_unsupported_rules() {
        let wb = fixture(
            "",
            r#"<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>TRUE</formula></cfRule><cfRule type="top10" priority="2" rank="1"/><cfRule type="uniqueValues" priority="3"/></conditionalFormatting>"#,
            "",
        );
        let mut w = WorkingParts::new(&wb.package);
        let ids = vec!["cf:3".into(), "cf:1".into()];
        apply_rule_edit(&mut w, &wb, &RuleEdit::Reorder { sheet_id: 1, ids }).unwrap();
        assert!(w
            .xml(PATH)
            .unwrap()
            .contains(r#"type="top10" priority="2""#));
        let rules = reopen(&w).conditional_formats(1).unwrap();
        let order: Vec<_> = rules.iter().map(|r| (r.id.as_str(), r.priority)).collect();
        assert_eq!(order, [("cf:1", 3), ("cf:3", 1)]);
    }
    #[test]
    fn x14_validations_are_read_and_enforced_but_read_only() {
        let ext = r#"<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidation type="list" allowBlank="1"><x14:formula1><xm:f>$B$1:$B$2</xm:f></x14:formula1><xm:sqref>A1:A3</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>"#;
        let wb = fixture(
            DATA,
            &format!(
                r#"<dataValidations count="1"><dataValidation type="whole" sqref="C1"><formula1>1</formula1></dataValidation></dataValidations>{ext}"#
            ),
            "",
        );
        let rules = wb.data_validations(1).unwrap();
        let ids: Vec<_> = rules.iter().map(|r| r.id.as_str()).collect();
        assert_eq!(ids, ["dv:1", "dvx:1"]);
        assert_eq!(rules[1].ranges, [range("A1:A3")]);
        assert_eq!(rules[1].formula1.as_deref(), Some("$B$1:$B$2"));
        let check = |n| validate_cell_value(&wb, 1, at("A2"), &CellValue::Number(n), &[]);
        assert_eq!(check(5.).unwrap(), Valid);
        assert!(matches!(check(6.).unwrap(), Stop { .. }));
        let mut w = WorkingParts::new(&wb.package);
        let delete = ValidationEdit::Delete {
            sheet_id: 1,
            id: "dvx:1".into(),
        };
        assert!(apply_validation_edit(&mut w, &wb, &delete).is_err());
    }
    #[test]
    fn computed_bounds_lists_and_thresholds_use_the_engine() {
        let body = r#"<conditionalFormatting sqref="A1:A3"><cfRule type="colorScale" priority="1"><colorScale><cfvo type="formula" val="MIN($A$1:$A$3)"/><cfvo type="formula" val="$A$3*1"/><color rgb="FF000000"/><color rgb="FFFFFFFF"/></colorScale></cfRule></conditionalFormatting><dataValidations count="3"><dataValidation type="decimal" operator="lessThanOrEqual" sqref="C1"><formula1>SUM($B$1:$B$2)</formula1></dataValidation><dataValidation type="list" sqref="C2"><formula1>OFFSET($B$2,0,0,2,1)</formula1></dataValidation><dataValidation type="whole" operator="greaterThan" sqref="C3"><formula1>NOSUCHFN(1)</formula1></dataValidation></dataValidations>"#;
        let wb = fixture(DATA, body, "");
        let check = |c, n| validate_cell_value(&wb, 1, at(c), &CellValue::Number(n), &[]);
        #[cfg(feature = "calc")]
        {
            assert_eq!(check("C1", 10.).unwrap(), Valid);
            assert!(matches!(check("C1", 11.).unwrap(), Stop { .. }));
            assert_eq!(check("C2", 7.).unwrap(), Valid);
            assert!(matches!(check("C2", 6.).unwrap(), Stop { .. }));
            assert!(matches!(
                check("C3", 1.),
                Err(XlsxError::UncomputableFormula { .. })
            ));
            let out = evaluate_conditional_formats(&wb, 1).unwrap();
            assert_eq!(out[&at("A3")].style.fill.fg_color, Some(rgb("FFFFFFFF")));
        }
        #[cfg(not(feature = "calc"))]
        {
            assert!(matches!(check("C1", 10.), Err(XlsxError::CalcUnavailable)));
            assert!(evaluate_conditional_formats(&wb, 1).unwrap().is_empty());
        }
    }
    #[test]
    fn warning_alerts_reach_edit_and_set_cell_outcomes() {
        let wb = fixture(
            "",
            r#"<dataValidations count="1"><dataValidation type="whole" operator="lessThan" errorStyle="warning" sqref="A1"><formula1>5</formula1></dataValidation></dataValidations>"#,
            "",
        );
        let value = EditValue::Number(7.);
        let (_, out) = wb
            .set_cell_bytes("Sheet1", at("A1"), value.clone())
            .unwrap();
        assert!(matches!(
            out.validation_alerts.as_slice(),
            [ValidationNotice {
                index: 1,
                result: Warning { .. },
                ..
            }]
        ));
        let set = XlsxEdit::Set {
            sheet_id: 1,
            coord: at("A1"),
            value,
        };
        let (_, out) = wb.apply_edits_bytes(&[set], Default::default()).unwrap();
        assert_eq!(out.validation_alerts[0].coord, at("A1"));
    }
}
