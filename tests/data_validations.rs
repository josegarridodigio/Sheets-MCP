//! Integration tests for the list-type data validations that
//! `read_template_metadata` returns.

use std::io::Write;
use std::path::{Path, PathBuf};

use sheets_mcp::file_source::FileSource;
use sheets_mcp::metadata::read_template_metadata;
use sheets_mcp::types::TemplateDataValidation;

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const MONTHS: [&str; 12] = [
    "ENE", "FEB", "MAR", "ABR", "MAY", "JUN", "JUL", "AGO", "SEP", "OCT", "NOV", "DIC",
];

fn test_dir() -> PathBuf {
    let dir = std::env::temp_dir().join("sheets_mcp_data_validations");
    std::fs::create_dir_all(&dir).unwrap();
    dir
}

fn inline_cell(reference: &str, text: &str) -> String {
    format!(r#"<c r="{reference}" t="inlineStr"><is><t>{text}</t></is></c>"#)
}

/// Sheet `Gastos` holds the lists and a same-sheet source in Z1:Z3; sheet
/// `Listas` holds the month codes in A1:A12, also named `Meses`.
fn create_workbook(name: &str) -> PathBuf {
    let path = test_dir().join(format!("{name}.xlsx"));
    let file = std::fs::File::create(&path).unwrap();
    let mut zip = zip::ZipWriter::new(file);
    let options = zip::write::SimpleFileOptions::default();
    let same_sheet_rows: String = ["E", "F", "P"]
        .iter()
        .enumerate()
        .map(|(i, v)| {
            format!(
                r#"<row r="{}">{}</row>"#,
                i + 1,
                inline_cell(&format!("Z{}", i + 1), v)
            )
        })
        .collect();
    let month_rows: String = MONTHS
        .iter()
        .enumerate()
        .map(|(i, v)| {
            format!(
                r#"<row r="{}">{}</row>"#,
                i + 1,
                inline_cell(&format!("A{}", i + 1), v)
            )
        })
        .collect();
    let validations = r#"<dataValidations count="6">
        <dataValidation type="list" allowBlank="1" sqref="C5:C200 E5:E200"><formula1>"ENE,FEB,MAR"</formula1></dataValidation>
        <dataValidation type="list" sqref="D5:D50"><formula1>$Z$1:$Z$3</formula1></dataValidation>
        <dataValidation type="list" sqref="G5:G50"><formula1>Meses</formula1></dataValidation>
        <dataValidation type="list" sqref="H5"><formula1>INDIRECT("Z"&amp;B1)</formula1></dataValidation>
        <dataValidation type="list" sqref="I5"><formula1>Perdida</formula1></dataValidation>
        <dataValidation type="decimal" sqref="J5"><formula1>0</formula1></dataValidation>
        </dataValidations>"#;
    let extension = r#"<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataValidations xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" count="1"><x14:dataValidation type="list" allowBlank="1"><x14:formula1><xm:f>'Listas'!$A$1:$A$12</xm:f></x14:formula1><xm:sqref>F5:F50</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>"#;
    let parts = [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>"#.to_string(),
        ),
        (
            "_rels/.rels",
            format!(r#"<Relationships xmlns="{PKG}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>"#),
        ),
        (
            "xl/workbook.xml",
            format!(r#"<workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets><sheet name="Gastos" sheetId="1" r:id="rId1"/><sheet name="Listas" sheetId="2" r:id="rId2"/></sheets><definedNames><definedName name="Meses">Listas!$A$1:$A$12</definedName><definedName name="Perdida">Borrada!$A$1:$A$3</definedName></definedNames></workbook>"#),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            format!(r#"<Relationships xmlns="{PKG}"><Relationship Id="rId1" Type="{REL}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{REL}/worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#),
        ),
        (
            "xl/worksheets/sheet1.xml",
            format!(r#"<worksheet xmlns="{MAIN}" xmlns:r="{REL}"><sheetData>{same_sheet_rows}</sheetData>{validations}{extension}</worksheet>"#),
        ),
        (
            "xl/worksheets/sheet2.xml",
            format!(r#"<worksheet xmlns="{MAIN}"><sheetData>{month_rows}</sheetData></worksheet>"#),
        ),
    ];
    for (name, content) in parts {
        zip.start_file(name, options).unwrap();
        zip.write_all(content.as_bytes()).unwrap();
    }
    zip.finish().unwrap();
    path
}

fn source(path: &Path) -> FileSource {
    FileSource::Path {
        file_path: path.display().to_string(),
    }
}

fn months() -> Option<Vec<String>> {
    Some(MONTHS.iter().map(|m| m.to_string()).collect())
}

fn by_sqref<'a>(lists: &'a [TemplateDataValidation], sqref: &str) -> &'a TemplateDataValidation {
    lists
        .iter()
        .find(|list| list.sqref == sqref)
        .unwrap_or_else(|| panic!("no list for {sqref}: {lists:?}"))
}

#[tokio::test]
async fn resolves_inline_range_and_named_lists() {
    let path = create_workbook("lists_resolved");
    let metadata = read_template_metadata(&source(&path), None).await.unwrap();
    let lists = &metadata.sheets[0].data_validations;
    assert_eq!(lists.len(), 6, "{lists:?}");
    let inline = by_sqref(lists, "C5:C200 E5:E200");
    assert_eq!(inline.formula, "\"ENE,FEB,MAR\"");
    assert_eq!(
        inline.values,
        Some(vec!["ENE".into(), "FEB".into(), "MAR".into()])
    );
    assert_eq!(
        by_sqref(lists, "D5:D50").values,
        Some(vec!["E".into(), "F".into(), "P".into()])
    );
    assert_eq!(by_sqref(lists, "G5:G50").values, months());
    assert_eq!(by_sqref(lists, "F5:F50").values, months());
    assert!(metadata.sheets[1].data_validations.is_empty());
}

#[tokio::test]
async fn unresolvable_lists_keep_their_formula_without_values() {
    let path = create_workbook("lists_unresolved");
    let metadata = read_template_metadata(&source(&path), Some("Gastos"))
        .await
        .unwrap();
    let lists = &metadata.sheets[0].data_validations;
    let dynamic = by_sqref(lists, "H5");
    assert_eq!(dynamic.formula, "INDIRECT(\"Z\"&B1)");
    assert_eq!(dynamic.values, None);
    assert_eq!(by_sqref(lists, "I5").values, None);
    let json = serde_json::to_value(dynamic).unwrap();
    assert_eq!(
        json,
        serde_json::json!({ "sqref": "H5", "formula": "INDIRECT(\"Z\"&B1)" })
    );
}

/// A month list as LibreOffice writes it when it converts a legacy `.xls`
/// template to `.xlsx` (the copy callers read `.xls` templates from).
#[tokio::test]
async fn reads_lists_from_a_libreoffice_conversion() {
    let path = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("tests/fixtures/libreoffice_list_validations.xlsx");
    let metadata = read_template_metadata(&source(&path), None).await.unwrap();
    let lists: Vec<&TemplateDataValidation> = metadata
        .sheets
        .iter()
        .flat_map(|sheet| sheet.data_validations.iter())
        .collect();
    assert!(!lists.is_empty(), "{metadata:?}");
    assert!(
        lists.iter().all(|list| list.values == months()),
        "{lists:?}"
    );
}
