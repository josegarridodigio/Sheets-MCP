//! List-type data validations of a template sheet and the values they allow.
//!
//! Lists come from `<dataValidation type="list">` in the sheet part and from
//! the `x14:dataValidation` extension Excel writes for lists that point to
//! another sheet. A list's `formula1` is resolved as:
//!
//! - an inline list (`"ENE,FEB,MAR"`) → its comma-separated items;
//! - a range reference (`$Z$1:$Z$12`, `Listas!$A$1:$A$12`, `'Hoja 2'!A:A`) →
//!   the non-empty values of those cells, row by row;
//! - a defined name (`Meses`) whose formula is such a reference → the same.
//!
//! Anything else (`INDIRECT(…)`, `OFFSET(…)`, external workbooks, unknown
//! names or sheets) is left unresolved: the caller gets the raw formula and
//! no values.

use std::collections::HashMap;
use std::path::Path;

use calamine::{Data, Reader as _};
use quick_xml::events::Event;
use quick_xml::Reader;

use crate::error::SheetsError;
use crate::types::TemplateDataValidation;

/// A list validation as the sheet part declares it.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct ListValidation {
    pub sqref: String,
    pub formula: String,
}

/// A workbook defined name; `local_sheet` is the index of the sheet it is
/// scoped to, `None` for a workbook-wide name.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct DefinedName {
    pub name: String,
    pub local_sheet: Option<usize>,
    pub formula: String,
}

/// A block of cells, zero-based; `None` ends are open (whole column or row).
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct CellBlock {
    pub sheet: Option<String>,
    pub first_row: u32,
    pub last_row: Option<u32>,
    pub first_col: u32,
    pub last_col: Option<u32>,
}

/// Where a list's values come from.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum ListSource {
    Inline(Vec<String>),
    Cells(CellBlock),
    Unresolved,
}

/// How many defined names may point to one another before giving up.
const MAX_NAME_DEPTH: usize = 4;

/// List validations of a sheet part, in document order.
pub(crate) fn list_validations(sheet_xml: &str) -> Result<Vec<ListValidation>, SheetsError> {
    let mut reader = Reader::from_str(sheet_xml);
    let mut validations = Vec::new();
    let mut current: Option<(bool, String, String)> = None;
    let mut capture: Option<&'static str> = None;
    loop {
        match reader.read_event().map_err(xml_error)? {
            Event::Start(e) => match e.local_name().as_ref() {
                b"dataValidation" => {
                    let is_list = attribute(&e, b"type").as_deref() == Some("list");
                    let sqref = attribute(&e, b"sqref").unwrap_or_default();
                    current = Some((is_list, sqref, String::new()));
                }
                b"formula1" if current.is_some() => capture = Some("formula"),
                b"sqref" if current.is_some() => capture = Some("sqref"),
                _ => {}
            },
            Event::Text(text) => {
                if let (Some(field), Some((_, sqref, formula))) = (capture, current.as_mut()) {
                    let value = text.unescape().map_err(xml_error)?;
                    match field {
                        "formula" => formula.push_str(&value),
                        _ => sqref.push_str(&value),
                    }
                }
            }
            Event::End(e) => match e.local_name().as_ref() {
                b"formula1" | b"sqref" => capture = None,
                b"dataValidation" => {
                    if let Some((true, sqref, formula)) = current.take() {
                        let (sqref, formula) = (sqref.trim(), formula.trim());
                        if !sqref.is_empty() && !formula.is_empty() {
                            validations.push(ListValidation {
                                sqref: sqref.to_string(),
                                formula: formula.to_string(),
                            });
                        }
                    }
                    current = None;
                }
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(validations)
}

/// `<definedName>` entries of `xl/workbook.xml`.
pub(crate) fn defined_names(workbook_xml: &str) -> Result<Vec<DefinedName>, SheetsError> {
    let mut reader = Reader::from_str(workbook_xml);
    let mut names = Vec::new();
    let mut current: Option<DefinedName> = None;
    loop {
        match reader.read_event().map_err(xml_error)? {
            Event::Start(e) if e.local_name().as_ref() == b"definedName" => {
                current = attribute(&e, b"name").map(|name| DefinedName {
                    name,
                    local_sheet: attribute(&e, b"localSheetId").and_then(|id| id.parse().ok()),
                    formula: String::new(),
                });
            }
            Event::Text(text) => {
                if let Some(name) = current.as_mut() {
                    name.formula.push_str(&text.unescape().map_err(xml_error)?);
                }
            }
            Event::End(e) if e.local_name().as_ref() == b"definedName" => {
                names.extend(current.take());
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(names)
}

/// Classifies a list formula; `sheet_index` scopes sheet-local names.
pub(crate) fn list_source(formula: &str, sheet_index: usize, names: &[DefinedName]) -> ListSource {
    resolve_formula(formula, sheet_index, names, 0)
}

fn resolve_formula(
    formula: &str,
    sheet_index: usize,
    names: &[DefinedName],
    depth: usize,
) -> ListSource {
    let formula = formula.trim();
    let formula = formula.strip_prefix('=').unwrap_or(formula).trim();
    if let Some(items) = inline_items(formula) {
        return ListSource::Inline(items);
    }
    if let Some(block) = cell_block(formula) {
        return ListSource::Cells(block);
    }
    if depth >= MAX_NAME_DEPTH || !is_name(formula) {
        return ListSource::Unresolved;
    }
    match defined_name(formula, sheet_index, names) {
        Some(name) => resolve_formula(&name.formula, sheet_index, names, depth + 1),
        None => ListSource::Unresolved,
    }
}

/// Items of a quoted inline list; `""` inside the quotes is one `"`.
fn inline_items(formula: &str) -> Option<Vec<String>> {
    let inner = formula.strip_prefix('"')?.strip_suffix('"')?;
    Some(
        inner
            .replace("\"\"", "\"")
            .split(',')
            .map(str::trim)
            .filter(|item| !item.is_empty())
            .map(str::to_string)
            .collect(),
    )
}

fn is_name(formula: &str) -> bool {
    let mut chars = formula.chars();
    chars
        .next()
        .is_some_and(|first| first.is_alphabetic() || first == '_' || first == '\\')
        && chars.all(|c| c.is_alphanumeric() || c == '_' || c == '.' || c == '\\')
}

/// A sheet-local name for this sheet wins over a workbook-wide one.
fn defined_name<'a>(
    name: &str,
    sheet_index: usize,
    names: &'a [DefinedName],
) -> Option<&'a DefinedName> {
    let matching = |scope: Option<usize>| {
        names
            .iter()
            .find(|entry| entry.local_sheet == scope && entry.name.eq_ignore_ascii_case(name))
    };
    matching(Some(sheet_index)).or_else(|| matching(None))
}

/// `A1`, `$A$1:$B$9`, `A:A`, `1:3`, with an optional (quoted) sheet name.
pub(crate) fn cell_block(formula: &str) -> Option<CellBlock> {
    let (sheet, range) = match formula.rsplit_once('!') {
        Some((sheet, range)) => (Some(sheet_name(sheet)?), range),
        None => (None, formula),
    };
    let (start, end) = range.split_once(':').unwrap_or((range, range));
    let (start_col, start_row) = cell_part(start)?;
    let (end_col, end_row) = cell_part(end)?;
    // Without `:` only a single cell is a reference (`A` or `1` is not).
    if !range.contains(':') && (start_col.is_none() || start_row.is_none()) {
        return None;
    }
    // Both ends must be the same kind: cells, whole columns or whole rows.
    if start_col.is_some() != end_col.is_some() || start_row.is_some() != end_row.is_some() {
        return None;
    }
    let ordered = |a: Option<u32>, b: Option<u32>| match (a, b) {
        (Some(a), Some(b)) => (a.min(b), Some(a.max(b))),
        _ => (0, None),
    };
    let (first_col, last_col) = ordered(start_col, end_col);
    let (first_row, last_row) = ordered(start_row, end_row);
    Some(CellBlock {
        sheet,
        first_row,
        last_row,
        first_col,
        last_col,
    })
}

/// Unquotes `'Hoja 2'` (`''` is one `'`); external workbooks are refused.
fn sheet_name(text: &str) -> Option<String> {
    let name = match text.strip_prefix('\'').and_then(|t| t.strip_suffix('\'')) {
        Some(quoted) => quoted.replace("''", "'"),
        None => text.to_string(),
    };
    (!name.is_empty() && !name.contains('[') && !name.contains(['(', ',', '"'])).then_some(name)
}

/// One end of a range: zero-based (column, row), either may be absent.
fn cell_part(text: &str) -> Option<(Option<u32>, Option<u32>)> {
    let text = text.trim().replace('$', "");
    let split = text
        .find(|c: char| c.is_ascii_digit())
        .unwrap_or(text.len());
    let (letters, digits) = text.split_at(split);
    if letters.is_empty() && digits.is_empty() {
        return None;
    }
    if !letters.chars().all(|c| c.is_ascii_alphabetic()) || letters.len() > 3 {
        return None;
    }
    let col = (!letters.is_empty()).then(|| column_index(letters));
    let row = match digits {
        "" => None,
        _ => Some(digits.parse::<u32>().ok().filter(|row| *row >= 1)? - 1),
    };
    Some((col, row))
}

fn column_index(letters: &str) -> u32 {
    letters.chars().fold(0, |index, c| {
        index * 26 + (c.to_ascii_uppercase() as u32 - 'A' as u32 + 1)
    }) - 1
}

/// Resolves every list of every sheet. `sheets` holds, in workbook order,
/// each sheet's name and its list validations.
pub(crate) fn resolve_lists(
    path: &Path,
    sheets: &[(String, Vec<ListValidation>)],
    names: &[DefinedName],
) -> Vec<Vec<TemplateDataValidation>> {
    let mut cells = CellReader::new(path);
    sheets
        .iter()
        .enumerate()
        .map(|(index, (sheet_name, lists))| {
            lists
                .iter()
                .map(|list| TemplateDataValidation {
                    sqref: list.sqref.clone(),
                    formula: list.formula.clone(),
                    values: match list_source(&list.formula, index, names) {
                        ListSource::Inline(items) => Some(items),
                        ListSource::Cells(block) => cells.values(&block, sheet_name),
                        ListSource::Unresolved => None,
                    },
                })
                .collect()
        })
        .collect()
}

/// Cached calamine reads of the sheets lists point to.
struct CellReader {
    workbook: Option<calamine::Sheets<std::io::BufReader<std::fs::File>>>,
    ranges: HashMap<String, Option<calamine::Range<Data>>>,
}

impl CellReader {
    fn new(path: &Path) -> Self {
        Self {
            workbook: calamine::open_workbook_auto(path).ok(),
            ranges: HashMap::new(),
        }
    }

    /// Non-empty values of a block, row by row; `None` when its sheet
    /// cannot be read.
    fn values(&mut self, block: &CellBlock, current_sheet: &str) -> Option<Vec<String>> {
        let sheet = block.sheet.as_deref().unwrap_or(current_sheet).to_string();
        let workbook = &mut self.workbook;
        let range = self
            .ranges
            .entry(sheet.clone())
            .or_insert_with(|| workbook.as_mut()?.worksheet_range(&sheet).ok())
            .as_ref()?;
        let Some((end_row, end_col)) = range.end() else {
            return Some(Vec::new());
        };
        let last_row = block.last_row.unwrap_or(end_row).min(end_row);
        let last_col = block.last_col.unwrap_or(end_col).min(end_col);
        Some(
            (block.first_row..=last_row)
                .flat_map(|row| (block.first_col..=last_col).map(move |col| (row, col)))
                .filter_map(|position| range.get_value(position).and_then(cell_text))
                .collect(),
        )
    }
}

/// A cell as list text: whole numbers without decimals, errors and blanks
/// left out.
fn cell_text(data: &Data) -> Option<String> {
    let text = match data {
        Data::Int(value) => value.to_string(),
        Data::Float(value) if value.fract() == 0.0 && value.abs() < 1e15 => {
            format!("{}", *value as i64)
        }
        Data::Float(value) => value.to_string(),
        Data::String(value) | Data::DateTimeIso(value) | Data::DurationIso(value) => {
            value.trim().to_string()
        }
        Data::Bool(value) => value.to_string().to_uppercase(),
        Data::DateTime(value) => value.as_f64().to_string(),
        Data::Error(_) | Data::Empty => String::new(),
    };
    (!text.is_empty()).then_some(text)
}

fn attribute(element: &quick_xml::events::BytesStart<'_>, key: &[u8]) -> Option<String> {
    element
        .attributes()
        .flatten()
        .find(|attr| attr.key.local_name().as_ref() == key)
        .and_then(|attr| attr.unescape_value().ok().map(|value| value.into_owned()))
}

fn xml_error(error: impl std::fmt::Display) -> SheetsError {
    SheetsError::Spreadsheet(format!("invalid template XML: {error}"))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn name(name: &str, local_sheet: Option<usize>, formula: &str) -> DefinedName {
        DefinedName {
            name: name.to_string(),
            local_sheet,
            formula: formula.to_string(),
        }
    }

    fn block(sheet: Option<&str>, rows: (u32, Option<u32>), cols: (u32, Option<u32>)) -> CellBlock {
        CellBlock {
            sheet: sheet.map(str::to_string),
            first_row: rows.0,
            last_row: rows.1,
            first_col: cols.0,
            last_col: cols.1,
        }
    }

    #[test]
    fn reads_plain_and_extension_list_validations() {
        let xml = r#"<worksheet xmlns="main" xmlns:x14="x14" xmlns:xm="xm"><dataValidations count="3">
            <dataValidation type="list" allowBlank="1" sqref="C5:C200 E5:E200"><formula1>"A,B"</formula1></dataValidation>
            <dataValidation type="whole" sqref="D5"><formula1>1</formula1></dataValidation>
            <dataValidation type="list" sqref="F5"/>
            </dataValidations><extLst><ext><x14:dataValidations><x14:dataValidation type="list">
            <x14:formula1><xm:f>Listas!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>G5:G9</xm:sqref>
            </x14:dataValidation></x14:dataValidations></ext></extLst></worksheet>"#;
        assert_eq!(
            list_validations(xml).unwrap(),
            vec![
                ListValidation {
                    sqref: "C5:C200 E5:E200".into(),
                    formula: "\"A,B\"".into()
                },
                ListValidation {
                    sqref: "G5:G9".into(),
                    formula: "Listas!$A$1:$A$3".into()
                },
            ]
        );
    }

    #[test]
    fn classifies_inline_lists() {
        assert_eq!(
            list_source("\"ENE, FEB,,\"\"X\"\"\"", 0, &[]),
            ListSource::Inline(vec!["ENE".into(), "FEB".into(), "\"X\"".into()])
        );
    }

    #[test]
    fn classifies_references() {
        assert_eq!(
            list_source("$Z$1:$Z$12", 0, &[]),
            ListSource::Cells(block(None, (0, Some(11)), (25, Some(25))))
        );
        assert_eq!(
            list_source("='Hoja ''2'''!B3", 0, &[]),
            ListSource::Cells(block(Some("Hoja '2'"), (2, Some(2)), (1, Some(1))))
        );
        assert_eq!(
            list_source("Listas!$A:$A", 0, &[]),
            ListSource::Cells(block(Some("Listas"), (0, None), (0, Some(0))))
        );
    }

    #[test]
    fn resolves_names_local_scope_first() {
        let names = [
            name("Meses", None, "Listas!$A$1:$A$12"),
            name("Meses", Some(1), "Otra!$B$1:$B$2"),
            name("Alias", None, "Meses"),
        ];
        assert_eq!(
            list_source("meses", 0, &names),
            ListSource::Cells(block(Some("Listas"), (0, Some(11)), (0, Some(0))))
        );
        assert_eq!(
            list_source("Meses", 1, &names),
            ListSource::Cells(block(Some("Otra"), (0, Some(1)), (1, Some(1))))
        );
        assert_eq!(
            list_source("Alias", 0, &names),
            ListSource::Cells(block(Some("Listas"), (0, Some(11)), (0, Some(0))))
        );
    }

    #[test]
    fn leaves_other_formulas_unresolved() {
        let names = [
            name("Loop", None, "Loop"),
            name("Dyn", None, "OFFSET(A1,0,0,5)"),
        ];
        for formula in [
            "INDIRECT(\"A\"&B1)",
            "Desconocido",
            "Loop",
            "Dyn",
            "[1]Hoja!$A$1:$A$3",
            "A1:B",
            "ABC",
        ] {
            assert_eq!(
                list_source(formula, 0, &names),
                ListSource::Unresolved,
                "{formula}"
            );
        }
    }

    #[test]
    fn reads_defined_names() {
        let xml = r#"<workbook><definedNames><definedName name="Meses">Listas!$A$1:$A$12</definedName><definedName name="Local" localSheetId="2">$B$1</definedName></definedNames></workbook>"#;
        assert_eq!(
            defined_names(xml).unwrap(),
            vec![
                name("Meses", None, "Listas!$A$1:$A$12"),
                name("Local", Some(2), "$B$1")
            ]
        );
    }
}
