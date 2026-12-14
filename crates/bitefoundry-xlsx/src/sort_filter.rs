use crate::reader::{attr, flag, number, rel_kind, relationships, walk};
use crate::{types::*, XlsxWorkbook};
use bitefoundry_opc::{rels_path_for, resolve_rel_target, OpcPackage};
use quick_xml::events::BytesStart;

impl XlsxWorkbook {
    pub fn find_cells(&self, _query: &FindQuery) -> Result<Vec<FindMatch>, XlsxError> {
        Err(XlsxError::UnsupportedStructuralOp("Find".into()))
    }
    pub fn plan_replace(
        &self,
        _query: &FindQuery,
        _replacement: &str,
    ) -> Result<ReplacePlan, XlsxError> {
        Err(XlsxError::UnsupportedStructuralOp("Replace".into()))
    }
}

#[derive(Default)]
pub(crate) struct FilterReader {
    range: Option<CellRange>,
    columns: Vec<FilterColumnMeta>,
    sort: Option<SortStateMeta>,
    headers: Option<u32>,
    totals: Option<u32>,
}

impl FilterReader {
    pub(crate) fn read(&mut self, part: &str, path: &str, e: &BytesStart) -> Result<(), XlsxError> {
        let path = path
            .strip_prefix("/worksheet")
            .or_else(|| path.strip_prefix("/table"))
            .unwrap_or(path);
        let range =
            || Ok::<_, XlsxError>(attr(part, e, "ref")?.as_deref().and_then(CellRange::parse));
        let rule = self.columns.last_mut().map(|c| &mut c.rule);
        match path {
            "" => {
                self.headers = number(part, e, "headerRowCount")?;
                self.totals = number(part, e, "totalsRowCount")?;
            }
            "/autoFilter" => self.range = range()?,
            "/autoFilter/filterColumn" => self.columns.push(FilterColumnMeta {
                col_offset: number(part, e, "colId")?.unwrap_or(0),
                rule: FilterColumnRule::Clear,
            }),
            "/autoFilter/filterColumn/filters" => {
                *rule.unwrap() = FilterColumnRule::Values {
                    include_blank: flag(part, e, "blank", false)?,
                    values: Vec::new(),
                };
            }
            "/autoFilter/filterColumn/filters/filter" => {
                if let Some(FilterColumnRule::Values { values, .. }) = rule {
                    values.extend(attr(part, e, "val")?);
                }
            }
            "/autoFilter/filterColumn/customFilters" => {
                *rule.unwrap() = FilterColumnRule::Custom {
                    and: flag(part, e, "and", false)?,
                    predicates: Vec::new(),
                };
            }
            "/autoFilter/filterColumn/customFilters/customFilter" => {
                let op = match attr(part, e, "operator")?.as_deref() {
                    Some("lessThan") => FilterOp::LessThan,
                    Some("lessThanOrEqual") => FilterOp::LessThanOrEqual,
                    Some("greaterThan") => FilterOp::GreaterThan,
                    Some("greaterThanOrEqual") => FilterOp::GreaterThanOrEqual,
                    Some("notEqual") => FilterOp::NotEqual,
                    _ => FilterOp::Equal,
                };
                if let Some(FilterColumnRule::Custom { predicates, .. }) = rule {
                    predicates.push((op, attr(part, e, "val")?.unwrap_or_default()));
                }
            }
            "/autoFilter/sortState" | "/sortState" => {
                if let Some(range) = range()? {
                    self.sort = Some(SortStateMeta {
                        range,
                        case_sensitive: flag(part, e, "caseSensitive", false)?,
                        keys: Vec::new(),
                    });
                }
            }
            "/autoFilter/sortState/sortCondition" | "/sortState/sortCondition" => {
                if let (Some(sort), Some(key)) = (&mut self.sort, range()?) {
                    sort.keys.push(SortKey {
                        col_offset: key.start.col.saturating_sub(sort.range.start.col),
                        descending: flag(part, e, "descending", false)?,
                    });
                }
            }
            _ => {}
        }
        Ok(())
    }

    pub(crate) fn finish(self, view: &mut SheetViewMeta, owner: FilterOwner) {
        if let Some(range) = self.range {
            view.auto_filters.push(AutoFilterMeta {
                owner,
                range,
                columns: self.columns,
                sort_state: self.sort,
                header_row_count: self.headers.unwrap_or(1),
                totals_row_count: self.totals.unwrap_or(0),
            });
        } else if owner == FilterOwner::Worksheet {
            view.sort_state = self.sort;
        }
    }
}

pub(crate) fn read_tables(
    package: &OpcPackage,
    sheet: &str,
    view: &mut SheetViewMeta,
) -> Result<(), XlsxError> {
    if package.has_part(&rels_path_for(sheet)) {
        for rel in relationships(package, sheet)?
            .into_iter()
            .filter(|r| rel_kind(r) == Some("table"))
        {
            let part = resolve_rel_target(sheet, &rel.target)?;
            let mut filter = FilterReader::default();
            walk(&part, &package.read_part_xml_utf8(&part)?, |path, node| {
                if let Some(e) = node.tag {
                    filter.read(&part, path, e)?;
                }
                Ok(())
            })?;
            filter.finish(view, FilterOwner::Table { rel_id: rel.id });
        }
    }
    Ok(())
}
