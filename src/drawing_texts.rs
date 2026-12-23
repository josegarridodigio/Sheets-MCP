//! Keeps the spaces of drawing text boxes when a workbook is written.
//!
//! umya-spreadsheet trims every text it reads from `xl/drawings/*.xml`, so
//! writing the workbook back would join the words of a text box that is split
//! into several runs. The texts are read from the source file directly and
//! put back into the written drawing part.

use std::io::{Read, Write};
use std::path::Path;

use quick_xml::events::{BytesEnd, BytesStart, BytesText, Event};
use quick_xml::{Reader, Writer};

use crate::error::SheetsError;

/// The run texts (`<a:t>`) of one drawing part, in document order.
pub(crate) struct DrawingTexts {
    part: String,
    texts: Vec<String>,
}

fn spreadsheet_error(error: impl std::fmt::Display) -> SheetsError {
    SheetsError::Spreadsheet(error.to_string())
}

fn is_drawing_part(name: &str) -> bool {
    name.starts_with("xl/drawings/") && name.ends_with(".xml")
}

fn is_text(name: quick_xml::name::QName) -> bool {
    name.local_name().as_ref() == b"t"
}

fn run_texts(xml: &str) -> Result<Vec<String>, SheetsError> {
    let mut reader = Reader::from_str(xml);
    let mut texts = Vec::new();
    loop {
        match reader.read_event().map_err(spreadsheet_error)? {
            Event::Start(e) if is_text(e.name()) => {
                let raw = reader.read_text(e.name()).map_err(spreadsheet_error)?;
                let text = quick_xml::escape::unescape(&raw).map_err(spreadsheet_error)?;
                texts.push(text.into_owned());
            }
            Event::Empty(e) if is_text(e.name()) => texts.push(String::new()),
            Event::Eof => return Ok(texts),
            _ => {}
        }
    }
}

/// Reads the run texts of every drawing part of an `.xlsx` file.
pub(crate) fn read_drawing_texts(path: &Path) -> Result<Vec<DrawingTexts>, SheetsError> {
    let mut archive =
        zip::ZipArchive::new(std::fs::File::open(path)?).map_err(spreadsheet_error)?;
    let parts: Vec<String> = archive
        .file_names()
        .filter(|name| is_drawing_part(name))
        .map(str::to_string)
        .collect();
    parts
        .into_iter()
        .map(|part| {
            let mut xml = String::new();
            archive
                .by_name(&part)
                .map_err(spreadsheet_error)?
                .read_to_string(&mut xml)?;
            let texts = run_texts(&xml)?;
            Ok(DrawingTexts { part, texts })
        })
        .collect()
}

/// Whether `written` is `source` with the spaces around its texts lost.
fn same_trimmed(source: &[String], written: &[String]) -> bool {
    source.len() == written.len()
        && source
            .iter()
            .zip(written)
            .all(|(before, after)| before.trim() == after.trim())
}

/// The source texts of a written part. Drawing parts can be renumbered on
/// write, so the part of the same name is only the first candidate.
fn source_texts<'a>(
    source: &'a [DrawingTexts],
    part: &str,
    written: &[String],
) -> Option<&'a [String]> {
    source
        .iter()
        .filter(|drawing| drawing.part == part)
        .chain(source)
        .map(|drawing| drawing.texts.as_slice())
        .find(|texts| same_trimmed(texts, written))
}

fn replace_run_texts(xml: &str, texts: &[String]) -> Result<Vec<u8>, SheetsError> {
    let mut reader = Reader::from_str(xml);
    let mut writer = Writer::new(Vec::new());
    let mut texts = texts.iter();
    let mut write_text = |writer: &mut Writer<Vec<u8>>, tag: BytesStart| {
        let name = String::from_utf8_lossy(tag.name().as_ref()).into_owned();
        let text = texts.next().map(String::as_str).unwrap_or_default();
        writer.write_event(Event::Start(tag))?;
        writer.write_event(Event::Text(BytesText::new(text)))?;
        writer.write_event(Event::End(BytesEnd::new(name)))
    };
    loop {
        match reader.read_event().map_err(spreadsheet_error)? {
            Event::Start(e) if is_text(e.name()) => {
                reader.read_text(e.name()).map_err(spreadsheet_error)?;
                write_text(&mut writer, e)?;
            }
            Event::Empty(e) if is_text(e.name()) => write_text(&mut writer, e)?,
            Event::Eof => return Ok(writer.into_inner()),
            event => writer.write_event(event)?,
        }
    }
}

/// The written part with the source texts, or `None` when there is nothing
/// to restore (or no source part matches it).
fn restored_part(
    source: &[DrawingTexts],
    part: &str,
    xml: &str,
) -> Result<Option<Vec<u8>>, SheetsError> {
    let written = run_texts(xml)?;
    match source_texts(source, part, &written) {
        Some(texts) if texts != written.as_slice() => replace_run_texts(xml, texts).map(Some),
        _ => Ok(None),
    }
}

/// Puts the `source` texts back into the drawing parts of the `.xlsx` file at
/// `path`, just written by umya-spreadsheet. Other parts are copied as they are.
pub(crate) fn restore_drawing_texts(
    path: &Path,
    source: &[DrawingTexts],
) -> Result<(), SheetsError> {
    if source.iter().all(|drawing| drawing.texts.is_empty()) {
        return Ok(());
    }
    let mut archive =
        zip::ZipArchive::new(std::fs::File::open(path)?).map_err(spreadsheet_error)?;
    let mut writer = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
    for index in 0..archive.len() {
        let mut file = archive.by_index(index).map_err(spreadsheet_error)?;
        let name = file.name().to_string();
        if is_drawing_part(&name) {
            let mut xml = String::new();
            file.read_to_string(&mut xml)?;
            let content = restored_part(source, &name, &xml)?.unwrap_or(xml.into_bytes());
            writer
                .start_file(name, zip::write::SimpleFileOptions::default())
                .map_err(spreadsheet_error)?;
            writer.write_all(&content)?;
        } else {
            writer.raw_copy_file(file).map_err(spreadsheet_error)?;
        }
    }
    let bytes = writer.finish().map_err(spreadsheet_error)?.into_inner();
    std::fs::write(path, bytes)?;
    Ok(())
}
