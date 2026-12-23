//! Writes keep the spaces of drawing text boxes and the column widths.

use std::io::{Read, Write};
use std::path::{Path, PathBuf};

use sheets_mcp::file_source::FileSource;
use sheets_mcp::metadata::read_template_metadata;
use sheets_mcp::rows::insert_rows;
use sheets_mcp::writer::{update_cell, update_cells};

const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const PACKAGE_REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CONTENT: &str = "application/vnd.openxmlformats-officedocument";

const NOTES: [&str; 3] = [
    "(1) Pick one of the options:",
    " · Red & blue ",
    "(2) Second  note",
];

fn drawing(texts: &str) -> String {
    format!(
        r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>7</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>12</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="Notes"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:lstStyle/>{texts}</xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"#
    )
}

fn sheet(value: u32) -> String {
    format!(
        r#"<worksheet xmlns="{MAIN}" xmlns:r="{REL}"><sheetFormatPr baseColWidth="10" defaultRowHeight="15"/><cols><col min="2" max="2" width="30" customWidth="1"/></cols><sheetData><row r="1"><c r="A1"><v>{value}</v></c><c r="B1"><v>3</v></c><c r="C1"><f>A1*B1</f><v>6</v></c></row></sheetData><drawing r:id="rId1"/></worksheet>"#
    )
}

/// Two sheets, each with a formula in a column of default width, a widened
/// column B and a text box whose words are split into several runs.
fn create_template(name: &str) -> PathBuf {
    let dir = std::env::temp_dir().join("sheets_mcp_write_preserves_layout");
    std::fs::create_dir_all(&dir).unwrap();
    let path = dir.join(format!("{name}.xlsx"));
    let mut zip = zip::ZipWriter::new(std::fs::File::create(&path).unwrap());
    let run = |text: &str| format!("<a:r><a:rPr lang=\"es-ES\"/><a:t>{text}</a:t></a:r>");
    let first = [
        format!(
            "<a:p>{}{}{}</a:p>",
            run("(1) Pick one"),
            run(" "),
            run("of the options:")
        ),
        format!("<a:p>{}{}</a:p>", run(" · Red "), run("&amp; blue ")),
        format!("<a:p>{}</a:p>", run("(2) Second  note")),
    ]
    .concat();
    let second = format!("<a:p>{}{}</a:p>", run("Other "), run("box"));
    let sheet_rels = |number: u32| {
        format!(
            r#"<Relationships xmlns="{PACKAGE_REL}"><Relationship Id="rId1" Type="{REL}/drawing" Target="../drawings/drawing{number}.xml"/></Relationships>"#
        )
    };
    let parts = [
        ("[Content_Types].xml", format!(r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="{CONTENT}.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="{CONTENT}.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="{CONTENT}.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="{CONTENT}.spreadsheetml.styles+xml"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="{CONTENT}.drawing+xml"/><Override PartName="/xl/drawings/drawing2.xml" ContentType="{CONTENT}.drawing+xml"/></Types>"#)),
        ("_rels/.rels", format!(r#"<Relationships xmlns="{PACKAGE_REL}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>"#)),
        ("xl/workbook.xml", format!(r#"<workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets><sheet name="One" sheetId="1" r:id="rId1"/><sheet name="Two" sheetId="2" r:id="rId2"/></sheets></workbook>"#)),
        ("xl/_rels/workbook.xml.rels", format!(r#"<Relationships xmlns="{PACKAGE_REL}"><Relationship Id="rId1" Type="{REL}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{REL}/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="{REL}/styles" Target="styles.xml"/></Relationships>"#)),
        ("xl/styles.xml", format!(r#"<styleSheet xmlns="{MAIN}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="1"><xf/></cellXfs></styleSheet>"#)),
        ("xl/worksheets/sheet1.xml", sheet(2)),
        ("xl/worksheets/sheet2.xml", sheet(5)),
        // Crossed on purpose: a part number is not a sheet number.
        ("xl/worksheets/_rels/sheet1.xml.rels", sheet_rels(2)),
        ("xl/worksheets/_rels/sheet2.xml.rels", sheet_rels(1)),
        ("xl/drawings/drawing2.xml", drawing(&first)),
        ("xl/drawings/drawing1.xml", drawing(&second)),
    ];
    for (name, content) in parts {
        zip.start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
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

/// `(number, width)` of the columns the first sheet declares.
fn declared_columns(path: &Path) -> Vec<(u32, f64)> {
    let book = umya_spreadsheet::reader::xlsx::read(path).unwrap();
    book.get_sheet_by_name("One")
        .unwrap()
        .get_column_dimensions()
        .iter()
        .map(|column| (*column.get_col_num(), *column.get_width()))
        .collect()
}

async fn assert_layout_kept(path: &Path, anchor: &str) {
    let metadata = read_template_metadata(&source(path), None).await.unwrap();
    let note = &metadata.sheets[0].drawing_notes[0];
    assert_eq!(note.anchor.as_deref(), Some(anchor));
    assert_eq!(note.paragraphs, NOTES);
    assert_eq!(
        metadata.sheets[1].drawing_notes[0].paragraphs,
        vec!["Other box"]
    );
    assert_eq!(declared_columns(path), vec![(2, 30.0)]);
}

#[tokio::test]
async fn update_cell_keeps_text_boxes_and_column_widths() {
    let path = create_template("update_cell");
    update_cell(&source(&path), None, "One", "D1", "9", "number")
        .await
        .unwrap();
    assert_layout_kept(&path, "A8").await;
}

#[tokio::test]
async fn update_cells_keeps_text_boxes_and_column_widths() {
    let path = create_template("update_cells");
    let output = path.with_file_name("update_cells_output.xlsx");
    let data: Vec<Vec<sheets_mcp::types::CellInput>> =
        serde_json::from_value(serde_json::json!([[4, 5]])).unwrap();
    update_cells(&source(&path), output.to_str(), "One", "D1", &data)
        .await
        .unwrap();
    assert_layout_kept(&output, "A8").await;
}

#[tokio::test]
async fn insert_rows_keeps_text_boxes_and_column_widths() {
    let path = create_template("insert_rows");
    insert_rows(&source(&path), None, "One", 1, 3, None)
        .await
        .unwrap();
    assert_layout_kept(&path, "A11").await;
}

/// A second write starts from the first one's output and must not degrade it.
#[tokio::test]
async fn repeated_writes_keep_the_text_box() {
    let path = create_template("repeated");
    for value in ["1", "2"] {
        update_cell(&source(&path), None, "One", "A1", value, "number")
            .await
            .unwrap();
    }
    assert_layout_kept(&path, "A8").await;
    let mut archive = zip::ZipArchive::new(std::fs::File::open(&path).unwrap()).unwrap();
    for index in 0..archive.len() {
        let mut content = Vec::new();
        archive
            .by_index(index)
            .unwrap()
            .read_to_end(&mut content)
            .unwrap();
        assert!(!content.is_empty());
    }
}
