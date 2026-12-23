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

const XDR: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const A: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";

fn shape(id: u32, runs: &[&str]) -> String {
    let runs: String = runs
        .iter()
        .map(|text| format!("<a:r><a:t>{text}</a:t></a:r>"))
        .collect();
    format!(
        r#"<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{id}" name="Box {id}"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:lstStyle/><a:p>{runs}</a:p></xdr:txBody></xdr:sp>"#
    )
}

fn cell_anchor(kind: &str, content: &str) -> String {
    let mark = |tag: &str, row: u32| {
        format!("<xdr:{tag}><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:{tag}>")
    };
    let size = match kind {
        "oneCellAnchor" => r#"<xdr:ext cx="900000" cy="900000"/>"#.to_string(),
        _ => mark("to", 12),
    };
    format!(
        "<xdr:{kind}>{}{size}{content}<xdr:clientData/></xdr:{kind}>",
        mark("from", 7)
    )
}

/// The template of [`create_template`] with other drawings on its two sheets.
fn create_with_drawings(name: &str, first: &[String], second: &[String]) -> PathBuf {
    let template = create_template(&format!("{name}_base"));
    let path = template.with_file_name(format!("{name}.xlsx"));
    let mut archive = zip::ZipArchive::new(std::fs::File::open(&template).unwrap()).unwrap();
    let mut zip = zip::ZipWriter::new(std::fs::File::create(&path).unwrap());
    for index in 0..archive.len() {
        let mut file = archive.by_index(index).unwrap();
        let mut content = String::new();
        file.read_to_string(&mut content).unwrap();
        let anchors = match file.name() {
            "xl/drawings/drawing2.xml" => Some(first),
            "xl/drawings/drawing1.xml" => Some(second),
            _ => None,
        };
        if let Some(anchors) = anchors {
            content = format!(
                r#"<xdr:wsDr xmlns:xdr="{XDR}" xmlns:a="{A}">{}</xdr:wsDr>"#,
                anchors.concat()
            );
        }
        zip.start_file(file.name(), zip::write::SimpleFileOptions::default())
            .unwrap();
        zip.write_all(content.as_bytes()).unwrap();
    }
    zip.finish().unwrap();
    path
}

/// Every run text of a sheet's drawing after writing one cell, sorted.
async fn runs_after_write(path: &Path, sheet_part: usize) -> Vec<String> {
    update_cell(&source(path), None, "One", "D1", "9", "number")
        .await
        .unwrap();
    let mut archive = zip::ZipArchive::new(std::fs::File::open(path).unwrap()).unwrap();
    let mut read = |part: &str| {
        let mut xml = String::new();
        archive
            .by_name(part)
            .unwrap()
            .read_to_string(&mut xml)
            .unwrap();
        xml
    };
    let rels = read(&format!("xl/worksheets/_rels/sheet{sheet_part}.xml.rels"));
    let part = rels
        .split("../")
        .nth(1)
        .and_then(|rest| rest.split('"').next())
        .unwrap();
    let mut runs: Vec<String> = read(&format!("xl/{part}"))
        .split("<a:t>")
        .skip(1)
        .map(|rest| rest.split("</a:t>").next().unwrap().to_string())
        .collect();
    runs.sort();
    runs
}

fn sorted(texts: &[&str]) -> Vec<String> {
    let mut texts: Vec<String> = texts.iter().map(|text| text.to_string()).collect();
    texts.sort();
    texts
}

/// umya writes the shapes of a drawing in another order.
#[tokio::test]
async fn reordered_shapes_keep_their_own_spaces() {
    let first = [
        cell_anchor("oneCellAnchor", &shape(2, &["Total ", "cost"])),
        cell_anchor("twoCellAnchor", &shape(3, &["Total", " cost"])),
    ];
    let path = create_with_drawings("reordered", &first, &[]);
    assert_eq!(
        runs_after_write(&path, 1).await,
        sorted(&["Total ", "cost", "Total", " cost"])
    );
}

/// A shape umya changes (it drops the field) does not affect the others.
#[tokio::test]
async fn an_unmatched_shape_does_not_affect_the_others() {
    let field = shape(3, &["Page "]).replace(
        "</a:p>",
        r#"<a:fld id="{0}" type="x"><a:t>7</a:t></a:fld></a:p>"#,
    );
    let first = [
        cell_anchor("twoCellAnchor", &shape(2, &["Pick one", " ", "of these"])),
        cell_anchor("twoCellAnchor", &field),
    ];
    let path = create_with_drawings("unmatched", &first, &[]);
    let runs = runs_after_write(&path, 1).await;
    assert!(["Pick one", " ", "of these"]
        .iter()
        .all(|text| runs.contains(&text.to_string())));
}

/// Same shape and same words on two sheets whose drawing parts are crossed.
#[tokio::test]
async fn sheets_with_equal_words_keep_their_own_spaces() {
    let first = [cell_anchor("twoCellAnchor", &shape(2, &["kilo ", "gram"]))];
    let second = [cell_anchor("twoCellAnchor", &shape(2, &["kilo", "gram"]))];
    let path = create_with_drawings("equal_words", &first, &second);
    assert_eq!(
        runs_after_write(&path, 1).await,
        sorted(&["kilo ", "gram"])
    );
    assert_eq!(runs_after_write(&path, 2).await, sorted(&["kilo", "gram"]));
}

/// A repair never blocks the write of a cell.
#[tokio::test]
async fn unusual_markup_does_not_fail_the_write() {
    let first = [cell_anchor(
        "twoCellAnchor",
        &shape(2, &["<![CDATA[Red & blue ]]>", "x <!-- a & b -->"]),
    )];
    let path = create_with_drawings("markup", &first, &[]);
    runs_after_write(&path, 1).await;
}
