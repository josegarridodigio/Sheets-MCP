//! Keeps the spaces of drawing text boxes when a workbook is written.
//!
//! umya-spreadsheet trims every text it reads from `xl/drawings/*.xml`, so
//! writing the workbook back would join the words of a text box that is split
//! into several runs. The texts are read from the source file directly and
//! put back into the written drawings, box by box: umya can renumber the
//! drawing parts, reorder the shapes of a drawing and drop some of them.
//!
//! This is a repair of an otherwise valid workbook, so it never fails a
//! write: what cannot be read or matched is logged and left as umya wrote it.

use std::collections::HashMap;
use std::io::{Cursor, Read, Seek, Write};
use std::path::Path;

use quick_xml::events::{BytesText, Event};
use quick_xml::{Reader, Writer};

use crate::error::SheetsError;
use crate::metadata::{attribute, read_part, relationships, sheet_entries};

/// One shape with its run texts (`<a:t>`), in document order.
struct TextBox {
    id: String,
    name: String,
    texts: Vec<String>,
}

/// The text boxes of every sheet, by sheet name.
#[derive(Default)]
pub(crate) struct DrawingTexts(HashMap<String, Vec<TextBox>>);

fn spreadsheet_error(error: impl std::fmt::Display) -> SheetsError {
    SheetsError::Spreadsheet(error.to_string())
}

/// The shapes (`<xdr:sp>`) of a drawing part, in document order.
fn text_boxes(xml: &str) -> Result<Vec<TextBox>, SheetsError> {
    let mut reader = Reader::from_str(xml);
    let mut boxes: Vec<TextBox> = Vec::new();
    let (mut in_shape, mut in_text) = (false, false);
    loop {
        let event = reader.read_event().map_err(spreadsheet_error)?;
        match &event {
            Event::Start(e) | Event::Empty(e) => {
                let opens = matches!(event, Event::Start(_));
                match e.local_name().as_ref() {
                    b"sp" if opens => {
                        in_shape = true;
                        boxes.push(TextBox {
                            id: String::new(),
                            name: String::new(),
                            texts: Vec::new(),
                        });
                    }
                    b"cNvPr" if in_shape => {
                        if let Some(shape) = boxes.last_mut() {
                            shape.id = attribute(e, b"id").unwrap_or_default();
                            shape.name = attribute(e, b"name").unwrap_or_default();
                        }
                    }
                    b"t" if in_shape => {
                        in_text = opens;
                        if let Some(shape) = boxes.last_mut() {
                            shape.texts.push(String::new());
                        }
                    }
                    _ => {}
                }
            }
            Event::End(e) => match e.local_name().as_ref() {
                b"sp" => in_shape = false,
                b"t" => in_text = false,
                _ => {}
            },
            Event::Text(_) | Event::CData(_) if in_text => {
                let text = match &event {
                    Event::Text(text) => text.unescape().map_err(spreadsheet_error)?.into_owned(),
                    Event::CData(data) => data.decode().map_err(spreadsheet_error)?.into_owned(),
                    _ => String::new(),
                };
                if let Some(last) = boxes.last_mut().and_then(|shape| shape.texts.last_mut()) {
                    last.push_str(&text);
                }
            }
            Event::Eof => return Ok(boxes),
            _ => {}
        }
    }
}

/// (sheet name, drawing part) of every sheet that has a drawing.
fn sheet_drawings<R: Read + Seek>(
    archive: &mut zip::ZipArchive<R>,
) -> Result<Vec<(String, String)>, SheetsError> {
    let workbook = "xl/workbook.xml";
    let workbook_rels = relationships(archive, workbook)?;
    let xml = read_part(archive, workbook)?.unwrap_or_default();
    let mut drawings = Vec::new();
    for (sheet, relation_id) in sheet_entries(&xml)? {
        let Some((_, sheet_part)) = workbook_rels.get(&relation_id) else {
            continue;
        };
        let rels = relationships(archive, sheet_part)?;
        let drawing = rels.into_values().find(|(kind, _)| kind.ends_with("/drawing"));
        drawings.extend(drawing.map(|(_, part)| (sheet, part)));
    }
    Ok(drawings)
}

fn read_sheet_texts(path: &Path) -> Result<DrawingTexts, SheetsError> {
    let mut archive =
        zip::ZipArchive::new(std::fs::File::open(path)?).map_err(spreadsheet_error)?;
    let mut sheets = HashMap::new();
    for (sheet, part) in sheet_drawings(&mut archive)? {
        match read_part(&mut archive, &part).and_then(|xml| text_boxes(&xml.unwrap_or_default())) {
            Ok(boxes) => {
                sheets.insert(sheet, boxes);
            }
            Err(error) => tracing::warn!("Text boxes of sheet '{sheet}' not read: {error}"),
        }
    }
    Ok(DrawingTexts(sheets))
}

/// Reads the text boxes of every sheet of an `.xlsx` file.
pub(crate) fn read_drawing_texts(path: &Path) -> DrawingTexts {
    read_sheet_texts(path).unwrap_or_else(|error| {
        tracing::warn!("Text boxes of the workbook not read: {error}");
        DrawingTexts::default()
    })
}

/// Whether `written` is `source` with the spaces around its texts lost.
fn is_trimmed_copy(source: &TextBox, written: &TextBox) -> bool {
    source.id == written.id
        && source.name == written.name
        && source.texts.len() == written.texts.len()
        && source
            .texts
            .iter()
            .zip(&written.texts)
            .all(|(before, after)| before.trim() == after.trim())
}

/// For each written box, the source texts to put back; `None` when they are
/// already the same or no source box matches.
fn texts_to_restore<'a>(
    source: &'a [TextBox],
    written: &[TextBox],
    sheet: &str,
) -> Vec<Option<&'a [String]>> {
    let mut pending: Vec<&TextBox> = source.iter().collect();
    written
        .iter()
        .map(|shape| {
            let position = pending.iter().position(|before| is_trimmed_copy(before, shape));
            if position.is_none() && !shape.texts.is_empty() {
                tracing::warn!(
                    "Text box '{}' of sheet '{sheet}' can lose spaces: it does not match the source",
                    shape.name
                );
            }
            let texts = pending.remove(position?).texts.as_slice();
            (texts != shape.texts.as_slice()).then_some(texts)
        })
        .collect()
}

fn replace_texts(xml: &str, boxes: &[Option<&[String]>]) -> Result<Vec<u8>, SheetsError> {
    let mut reader = Reader::from_str(xml);
    let mut writer = Writer::new(Vec::new());
    let mut boxes = boxes.iter();
    let mut texts: Option<std::slice::Iter<String>> = None;
    let mut replacing = false;
    loop {
        let event = reader.read_event().map_err(spreadsheet_error)?;
        match &event {
            Event::Start(e) if e.local_name().as_ref() == b"sp" => {
                texts = boxes.next().copied().flatten().map(|list| list.iter());
            }
            Event::End(e) if e.local_name().as_ref() == b"sp" => texts = None,
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == b"t" => {
                if let Some(text) = texts.as_mut().and_then(Iterator::next) {
                    writer.write_event(Event::Start(e.borrow()))?;
                    writer.write_event(Event::Text(BytesText::new(text)))?;
                    if matches!(event, Event::Empty(_)) {
                        writer.write_event(Event::End(e.to_end()))?;
                    } else {
                        replacing = true;
                    }
                    continue;
                }
            }
            Event::End(e) if e.local_name().as_ref() == b"t" => replacing = false,
            Event::Eof => return Ok(writer.into_inner()),
            _ => {}
        }
        if !replacing {
            writer.write_event(event)?;
        }
    }
}

/// The written part with the source texts, or `None` with nothing to restore.
fn restored_part(
    source: &[TextBox],
    xml: &str,
    sheet: &str,
) -> Result<Option<Vec<u8>>, SheetsError> {
    let restore = texts_to_restore(source, &text_boxes(xml)?, sheet);
    if restore.iter().all(Option::is_none) {
        return Ok(None);
    }
    replace_texts(xml, &restore).map(Some)
}

/// Drawing part → its restored content, for the parts that change.
fn restored_parts<R: Read + Seek>(
    archive: &mut zip::ZipArchive<R>,
    source: &DrawingTexts,
) -> Result<HashMap<String, Vec<u8>>, SheetsError> {
    let mut restored = HashMap::new();
    for (sheet, part) in sheet_drawings(archive)? {
        let Some(boxes) = source.0.get(&sheet) else {
            continue;
        };
        let xml = read_part(archive, &part)?.unwrap_or_default();
        if let Some(content) = restored_part(boxes, &xml, &sheet)? {
            restored.insert(part, content);
        }
    }
    Ok(restored)
}

/// The workbook with the restored parts, or `None` when no part changes.
fn restored_workbook(
    workbook: &[u8],
    source: &DrawingTexts,
) -> Result<Option<Vec<u8>>, SheetsError> {
    let mut archive = zip::ZipArchive::new(Cursor::new(workbook)).map_err(spreadsheet_error)?;
    let restored = restored_parts(&mut archive, source)?;
    if restored.is_empty() {
        return Ok(None);
    }
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..archive.len() {
        let file = archive.by_index_raw(index).map_err(spreadsheet_error)?;
        match restored.get(file.name()) {
            Some(content) => {
                writer
                    .start_file(file.name(), zip::write::SimpleFileOptions::default())
                    .map_err(spreadsheet_error)?;
                writer.write_all(content)?;
            }
            None => writer.raw_copy_file(file).map_err(spreadsheet_error)?,
        }
    }
    Ok(Some(writer.finish().map_err(spreadsheet_error)?.into_inner()))
}

/// Puts the `source` texts back into the drawings of a workbook just written
/// by umya-spreadsheet. Other parts are copied as they are.
pub(crate) fn restore_drawing_texts(workbook: Vec<u8>, source: &DrawingTexts) -> Vec<u8> {
    if source.0.values().flatten().all(|shape| shape.texts.is_empty()) {
        return workbook;
    }
    match restored_workbook(&workbook, source) {
        Ok(restored) => restored.unwrap_or(workbook),
        Err(error) => {
            tracing::warn!("Spaces of the text boxes not restored: {error}");
            workbook
        }
    }
}
