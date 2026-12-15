//! Replace ranges of displayed text without rebuilding run properties.
//! Covers slides, their notes and the SmartArt data and drawing parts they use.
use crate::{
    slide_ops::{nodes, related, slides, Change},
    xml_util::*,
    Result, WorkingParts,
};
use bitefoundry_opc::resolve_rel_target;
use std::collections::{BTreeMap, BTreeSet};

fn replace_group(
    xml: &str,
    group: &[&Element],
    pairs: &[(&str, &str)],
    edits: &mut Vec<Change>,
) -> Result<usize> {
    let mut text = String::new();
    let mut runs = vec![];
    for t in group {
        let start = text.len();
        text += &t.text;
        runs.push((start, t.text.clone()));
    }
    let mut matches = vec![];
    let mut pos = 0;
    while let Some((start, needle, value)) = pairs
        .iter()
        .filter(|(k, _)| !k.is_empty())
        .filter_map(|&(k, v)| Some((pos + text[pos..].find(k)?, k, v)))
        .min_by_key(|m| m.0)
    {
        pos = start + needle.len();
        matches.push((start, pos, value));
    }
    for &(start, end, value) in matches.iter().rev() {
        for (i, (offset, s)) in runs.iter_mut().enumerate() {
            let limit = *offset + group[i].text.len();
            if limit <= start || *offset >= end {
                continue;
            }
            let replacement = if *offset <= start { value } else { "" };
            s.replace_range(
                start.saturating_sub(*offset)..end.min(limit) - *offset,
                replacement,
            );
        }
    }
    for (t, (_, s)) in group.iter().zip(runs) {
        if t.text != s {
            if (s.trim() != s || s.contains("  ")) && t.attr("xml:space") != Some("preserve") {
                edits.push((
                    t.span.start..t.body,
                    patch_attr(t.open(xml), "xml:space", Some("preserve"))?,
                ));
            }
            edits.push((t.body..t.close, xml_escape_text(&s).into_owned()))
        }
    }
    Ok(matches.len())
}
fn replace(w: &mut WorkingParts<'_>, main: &str, pairs: &[(&str, &str)]) -> Result<usize> {
    for (_, v) in pairs {
        validate_xml10_str(v)?
    }
    let mut count = 0;
    let mut seen = BTreeSet::new();
    for (_, _, slide) in slides(w, main)? {
        let mut parts = vec![slide.clone()];
        parts.extend(related(w, &slide, REL_NOTES_SLIDE)?);
        for r in w.read_rels(&slide)? {
            if !r.is_external()
                && matches!(r.rel_type.as_str(), REL_DIAGRAM_DATA | REL_DIAGRAM_DRAWING)
            {
                parts.push(resolve_rel_target(&slide, &r.target)?);
            }
        }
        for path in parts {
            if !seen.insert(path.clone()) {
                continue;
            }
            let xml = w.read_utf8(&path)?;
            let root = scan(&xml, None)?;
            let mut edits = vec![];
            for p in nodes(&root)
                .filter(|n| n.is(NS_DML, "p") || n.is(NS_MC, "Choice") || n.is(NS_MC, "Fallback"))
            {
                let mut group = vec![];
                for r in &p.children {
                    let t = r.a("t").filter(|n| !n.text.is_empty());
                    let linked = r.a("rPr").and_then(|pr| pr.a("hlinkClick")).is_some();
                    // Links and fields replace inside their own text only.
                    let alone = linked || r.is(NS_DML, "fld");
                    if !r.is(NS_DML, "r") || alone {
                        count += replace_group(&xml, &group, pairs, &mut edits)?;
                        group.clear();
                        if !r.is(NS_DML, "r") && !r.is(NS_DML, "fld") {
                            continue;
                        }
                    }
                    if let Some(t) = t {
                        if alone {
                            count += replace_group(&xml, &[t], pairs, &mut edits)?
                        } else {
                            group.push(t)
                        }
                    }
                }
                count += replace_group(&xml, &group, pairs, &mut edits)?;
            }
            if !edits.is_empty() {
                w.stage(&path, splice(&xml, edits)?)
            }
        }
    }
    Ok(count)
}
pub fn replace_text(
    w: &mut WorkingParts<'_>,
    main: &str,
    find: &str,
    replacement: &str,
) -> Result<usize> {
    replace(w, main, &[(find, replacement)])
}
pub fn fill_template(
    w: &mut WorkingParts<'_>,
    main: &str,
    values: &BTreeMap<String, String>,
) -> Result<usize> {
    let keys: Vec<_> = values.keys().map(|k| format!("{{{{{k}}}}}")).collect();
    replace(
        w,
        main,
        &keys
            .iter()
            .zip(values.values())
            .map(|(k, v)| (k.as_str(), v.as_str()))
            .collect::<Vec<_>>(),
    )
}
