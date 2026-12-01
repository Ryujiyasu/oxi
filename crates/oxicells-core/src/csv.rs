// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

//! Comma- and tab-separated text, opened as a one-sheet workbook and written
//! back as text.
//!
//! A CSV file is edited as a workbook (the grid, formulas, number formats)
//! and saved as the text it came from: the same encoding, delimiter, line
//! ending and quoting. A file opened and saved with one cell changed differs
//! from the original in that cell alone, wherever that is possible.
//!
//! That rules out reading the way Excel does. Excel turns `007` into 7,
//! `1/2` into a date and `1.50` into 1.5, and its next save writes those back
//! changed. Here a field becomes a number only when the number writes back as
//! the very same text (`42`, `-3.5`, `0.25`); everything else stays text,
//! exactly as it was.

use std::io::{Cursor, Write};

use serde::{Deserialize, Serialize};

use crate::editor::{CellEditValue, XlsxEditor};
use crate::ir::{CellValue, Sheet};
use crate::parser::{parse_xlsx, XlsxError};

/// How the text was encoded.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum CsvEncoding {
    Utf8,
    /// UTF-8 behind a byte-order mark, as Excel's "CSV UTF-8" writes it.
    Utf8Bom,
    /// UTF-16 little-endian behind its byte-order mark: Excel's "Unicode text".
    Utf16Le,
    /// Shift_JIS (Windows code page 932): what Japanese Excel writes as plain CSV.
    ShiftJis,
}

/// Everything about the text besides the fields it holds, so a save writes the
/// file in the form it was read in.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct CsvDialect {
    pub encoding: CsvEncoding,
    pub delimiter: char,
    /// `"\r\n"` or `"\n"`.
    pub line_ending: String,
    /// The last record ends with a line ending.
    pub final_line_ending: bool,
    /// Every field the file held was quoted, so every field is written quoted.
    pub quote_all: bool,
}

impl Default for CsvDialect {
    fn default() -> Self {
        Self {
            encoding: CsvEncoding::Utf8,
            delimiter: ',',
            line_ending: "\r\n".into(),
            final_line_ending: true,
            quote_all: false,
        }
    }
}

/// Decode the text and split it into records of fields.
///
/// `delimiter` is the file type's own (a tab for `.tsv`); without one the
/// first record decides between a comma, a semicolon and a tab.
pub fn read_csv(bytes: &[u8], delimiter: Option<char>) -> (Vec<Vec<String>>, CsvDialect) {
    let (text, encoding) = decode(bytes);
    let delimiter = delimiter.unwrap_or_else(|| sniff_delimiter(&text));
    let line_ending = match text.find('\n') {
        Some(at) if at > 0 && text.as_bytes()[at - 1] == b'\r' => "\r\n",
        Some(_) => "\n",
        None => "\r\n",
    };

    let mut records: Vec<Vec<String>> = Vec::new();
    let mut record: Vec<String> = Vec::new();
    let mut field = String::new();
    let mut quoted = false; // inside quotes
    let mut was_quoted = false; // this field opened with a quote
    let mut fields = 0usize;
    let mut quoted_fields = 0usize;
    let mut chars = text.chars().peekable();
    let mut final_line_ending = false;

    let mut end_field = |field: &mut String, record: &mut Vec<String>, was_quoted: &mut bool| {
        if !field.is_empty() || *was_quoted {
            fields += 1;
            if *was_quoted {
                quoted_fields += 1;
            }
        }
        record.push(std::mem::take(field));
        *was_quoted = false;
    };

    while let Some(c) = chars.next() {
        final_line_ending = false;
        if quoted {
            if c == '"' {
                if chars.peek() == Some(&'"') {
                    chars.next();
                    field.push('"');
                } else {
                    quoted = false;
                }
            } else {
                field.push(c);
            }
            continue;
        }
        match c {
            '"' if field.is_empty() && !was_quoted => {
                quoted = true;
                was_quoted = true;
            }
            c if c == delimiter => end_field(&mut field, &mut record, &mut was_quoted),
            '\r' if chars.peek() == Some(&'\n') => {}
            '\r' | '\n' => {
                end_field(&mut field, &mut record, &mut was_quoted);
                records.push(std::mem::take(&mut record));
                final_line_ending = true;
            }
            c => field.push(c),
        }
    }
    if !final_line_ending && (!field.is_empty() || was_quoted || !record.is_empty()) {
        end_field(&mut field, &mut record, &mut was_quoted);
        records.push(record);
    }

    let dialect = CsvDialect {
        encoding,
        delimiter,
        line_ending: line_ending.into(),
        final_line_ending: final_line_ending || records.is_empty(),
        quote_all: fields > 0 && quoted_fields == fields,
    };
    (records, dialect)
}

/// Write records as text in `dialect`.
///
/// Fails, rather than writing a stand-in, when a character has no Shift_JIS
/// form: a file that silently lost characters is worse than a save that
/// says which one it could not write.
pub fn write_csv(records: &[Vec<String>], dialect: &CsvDialect) -> Result<Vec<u8>, String> {
    let mut text = String::new();
    for (i, record) in records.iter().enumerate() {
        if i > 0 {
            text.push_str(&dialect.line_ending);
        }
        for (j, field) in record.iter().enumerate() {
            if j > 0 {
                text.push(dialect.delimiter);
            }
            let needs_quotes = dialect.quote_all
                || field.contains(dialect.delimiter)
                || field.contains('"')
                || field.contains('\n')
                || field.contains('\r');
            if needs_quotes {
                text.push('"');
                text.push_str(&field.replace('"', "\"\""));
                text.push('"');
            } else {
                text.push_str(field);
            }
        }
    }
    if dialect.final_line_ending && !records.is_empty() {
        text.push_str(&dialect.line_ending);
    }
    encode(&text, dialect.encoding)
}

/// Open CSV text as a workbook package of one sheet named `sheet_name`, as
/// Excel opens it, with the dialect needed to write it back.
pub fn csv_to_xlsx(
    bytes: &[u8],
    sheet_name: &str,
    delimiter: Option<char>,
) -> Result<(Vec<u8>, CsvDialect), XlsxError> {
    let (records, dialect) = read_csv(bytes, delimiter);
    let blank = blank_workbook(&sheet_title(sheet_name))?;
    let mut editor = XlsxEditor::new(&blank)?;
    for (r, record) in records.iter().enumerate() {
        for (c, field) in record.iter().enumerate() {
            if field.is_empty() {
                continue;
            }
            let value = match exact_number(field) {
                Some(n) => CellEditValue::Number(n),
                None => CellEditValue::String(field.clone()),
            };
            editor.set_cell_value(0, r as u32 + 1, c as u32, value);
        }
    }
    Ok((editor.save()?, dialect))
}

/// Write one sheet of a workbook package as CSV text in `dialect`.
///
/// What is written is what the cells show, as Excel saves CSV: a formula's
/// answer rather than the formula, and a number in its number format. Every
/// record is as wide as the sheet's widest, so a column left empty at the end
/// of a row still has its delimiter.
pub fn xlsx_sheet_to_csv(xlsx: &[u8], sheet_index: usize, dialect: &CsvDialect) -> Result<Vec<u8>, String> {
    let book = parse_xlsx(xlsx).map_err(|e| e.to_string())?;
    let sheet = book
        .sheets
        .get(sheet_index)
        .ok_or_else(|| format!("the workbook has no sheet {}", sheet_index + 1))?;
    write_csv(&sheet_records(sheet), dialect)
}

/// The sheet's cells as records: rows from the first to the last with
/// anything in them, columns from A to the widest.
pub fn sheet_records(sheet: &Sheet) -> Vec<Vec<String>> {
    let filled = |cell: &&crate::ir::Cell| !matches!(cell.value, CellValue::Empty);
    let last_row = sheet
        .rows
        .iter()
        .filter(|row| row.cells.iter().any(|c| filled(&c)))
        .map(|row| row.index)
        .max()
        .unwrap_or(0);
    let width = sheet
        .rows
        .iter()
        .flat_map(|row| row.cells.iter().filter(filled))
        .map(|cell| cell.col + 1)
        .max()
        .unwrap_or(0) as usize;

    let mut records = vec![vec![String::new(); width]; last_row as usize];
    for row in &sheet.rows {
        if row.index == 0 || row.index > last_row {
            continue;
        }
        let record = &mut records[row.index as usize - 1];
        for cell in &row.cells {
            if (cell.col as usize) < width {
                record[cell.col as usize] = cell_text(cell);
            }
        }
    }
    records
}

/// What a cell shows, as CSV holds it.
fn cell_text(cell: &crate::ir::Cell) -> String {
    match &cell.value {
        CellValue::Empty => String::new(),
        CellValue::String(s) => s.clone(),
        CellValue::Utf16(units) => String::from_utf16_lossy(units),
        CellValue::Boolean(b) => if *b { "TRUE" } else { "FALSE" }.into(),
        CellValue::Error(e) => e.clone(),
        CellValue::Number(n) => match cell.style.number_format.as_deref() {
            Some(format) if !format.eq_ignore_ascii_case("general") && !format.is_empty() => {
                crate::format_number(*n, format)
            }
            _ => general_number(*n),
        },
    }
}

/// A number as General writes it into CSV: every digit it has, up to the
/// fifteen Excel keeps, without an exponent while it fits.
pub fn general_number(n: f64) -> String {
    if !n.is_finite() {
        return "#NUM!".into();
    }
    if n == 0.0 {
        return "0".into();
    }
    // Fifteen significant digits, then the shortest text that reads back as
    // that rounded value.
    let rounded: f64 = format!("{:.14e}", n).parse().unwrap_or(n);
    let text = format!("{}", rounded);
    if rounded.abs() >= 1e21 || (rounded.abs() < 1e-9) {
        let e = format!("{:e}", rounded);
        return e.replace('e', "E+").replace("E+-", "E-");
    }
    text
}

/// The number a field holds, when writing that number gives the field back.
fn exact_number(field: &str) -> Option<f64> {
    let bytes = field.as_bytes();
    // Only plain decimals: no sign but '-', no exponent, no 'inf' or 'NaN'.
    let digits = field.strip_prefix('-').unwrap_or(field);
    if digits.is_empty()
        || !digits.bytes().all(|b| b.is_ascii_digit() || b == b'.')
        || !bytes.iter().any(u8::is_ascii_digit)
    {
        return None;
    }
    let n: f64 = field.parse().ok()?;
    (general_number(n) == field).then_some(n)
}

fn decode(bytes: &[u8]) -> (String, CsvEncoding) {
    if let Some(rest) = bytes.strip_prefix(&[0xEF, 0xBB, 0xBF]) {
        return (String::from_utf8_lossy(rest).into_owned(), CsvEncoding::Utf8Bom);
    }
    if let Some(rest) = bytes.strip_prefix(&[0xFF, 0xFE]) {
        let (text, _) = encoding_rs::UTF_16LE.decode_without_bom_handling(rest);
        return (text.into_owned(), CsvEncoding::Utf16Le);
    }
    match std::str::from_utf8(bytes) {
        Ok(text) => (text.to_owned(), CsvEncoding::Utf8),
        Err(_) => {
            let (text, _) = encoding_rs::SHIFT_JIS.decode_without_bom_handling(bytes);
            (text.into_owned(), CsvEncoding::ShiftJis)
        }
    }
}

fn encode(text: &str, encoding: CsvEncoding) -> Result<Vec<u8>, String> {
    Ok(match encoding {
        CsvEncoding::Utf8 => text.as_bytes().to_vec(),
        CsvEncoding::Utf8Bom => {
            let mut out = vec![0xEF, 0xBB, 0xBF];
            out.extend_from_slice(text.as_bytes());
            out
        }
        CsvEncoding::Utf16Le => {
            let mut out = vec![0xFF, 0xFE];
            for unit in text.encode_utf16() {
                out.extend_from_slice(&unit.to_le_bytes());
            }
            out
        }
        CsvEncoding::ShiftJis => {
            let mut encoder = encoding_rs::SHIFT_JIS.new_encoder();
            let mut out = Vec::with_capacity(text.len());
            let mut rest = text;
            loop {
                let capacity = encoder
                    .max_buffer_length_from_utf8_without_replacement(rest.len())
                    .unwrap_or(rest.len() * 2 + 16);
                let mut buffer = vec![0u8; capacity];
                let (result, read, written) =
                    encoder.encode_from_utf8_without_replacement(rest, &mut buffer, true);
                out.extend_from_slice(&buffer[..written]);
                rest = &rest[read..];
                match result {
                    encoding_rs::EncoderResult::InputEmpty => break,
                    encoding_rs::EncoderResult::OutputFull => continue,
                    encoding_rs::EncoderResult::Unmappable(c) => {
                        return Err(format!(
                            "'{c}' (U+{:04X}) has no Shift_JIS form, so this file cannot be saved in its own encoding",
                            c as u32
                        ));
                    }
                }
            }
            out
        }
    })
}

/// The delimiter the first record uses most, outside quotes.
fn sniff_delimiter(text: &str) -> char {
    let mut counts = [(',', 0usize), (';', 0), ('\t', 0)];
    let mut quoted = false;
    for c in text.chars() {
        match c {
            '"' => quoted = !quoted,
            '\n' | '\r' if !quoted => break,
            _ if !quoted => {
                for (d, n) in counts.iter_mut() {
                    if *d == c {
                        *n += 1;
                    }
                }
            }
            _ => {}
        }
    }
    // A comma wins ties: a file with none of the three is one column either way.
    let best = counts.iter().max_by_key(|(_, n)| *n).unwrap();
    if best.1 > counts[0].1 { best.0 } else { ',' }
}

/// A sheet name made from the file's, as Excel makes it: no characters a
/// sheet name may not hold, and no more than 31 of them.
fn sheet_title(name: &str) -> String {
    let stem = name.rsplit(['/', '\\']).next().unwrap_or(name);
    let stem = match stem.rfind('.') {
        Some(at) if at > 0 => &stem[..at],
        _ => stem,
    };
    let clean: String = stem
        .chars()
        .map(|c| if matches!(c, '[' | ']' | ':' | '*' | '?' | '/' | '\\') { '_' } else { c })
        .take(31)
        .collect();
    let clean = clean.trim_matches('\'').to_string();
    if clean.is_empty() { "Sheet1".into() } else { clean }
}

/// The smallest workbook Excel opens: one empty sheet, one style.
fn blank_workbook(sheet_name: &str) -> Result<Vec<u8>, XlsxError> {
    one_sheet_package(
        sheet_name,
        concat!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>"#
        ),
    )
}

/// A package of one sheet holding `sheet_xml`, with the one style a blank
/// workbook has.
fn one_sheet_package(sheet_name: &str, sheet_xml: &str) -> Result<Vec<u8>, XlsxError> {
    let escaped = sheet_name
        .replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
        .replace('"', "&quot;");
    let parts: [(&str, String); 6] = [
        ("[Content_Types].xml", concat!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">"#,
            r#"<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>"#,
            r#"<Default Extension="xml" ContentType="application/xml"/>"#,
            r#"<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>"#,
            r#"<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>"#,
            r#"<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>"#,
            r#"</Types>"#).into()),
        ("_rels/.rels", concat!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
            r#"<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>"#,
            r#"</Relationships>"#).into()),
        ("xl/workbook.xml", format!(concat!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" "#,
            r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">"#,
            r#"<sheets><sheet name="{}" sheetId="1" r:id="rId1"/></sheets></workbook>"#), escaped)),
        ("xl/_rels/workbook.xml.rels", concat!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
            r#"<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>"#,
            r#"<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>"#,
            r#"</Relationships>"#).into()),
        ("xl/worksheets/sheet1.xml", sheet_xml.into()),
        // Japanese Excel's default face, which it also opens CSV text in.
        ("xl/styles.xml", concat!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
            r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">"#,
            r#"<fonts count="1"><font><sz val="11"/><color theme="1"/><name val="游ゴシック"/><family val="2"/></font></fonts>"#,
            r#"<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>"#,
            r#"<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>"#,
            r#"<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>"#,
            r#"<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>"#,
            r#"<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>"#,
            r#"</styleSheet>"#).into()),
    ];

    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default()
        .compression_method(zip::CompressionMethod::Deflated);
    for (name, body) in parts {
        zip.start_file(name, options).map_err(|e| XlsxError::InvalidData(e.to_string()))?;
        zip.write_all(body.as_bytes()).map_err(|e| XlsxError::InvalidData(e.to_string()))?;
    }
    let cursor = zip.finish().map_err(|e| XlsxError::InvalidData(e.to_string()))?;
    Ok(cursor.into_inner())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn reads_quotes_delimiters_and_line_endings() {
        let (records, dialect) = read_csv(b"a,\"b,c\",\"say \"\"hi\"\"\"\r\n1,\"two\nlines\",\r\n", None);
        assert_eq!(records, vec![
            vec!["a".to_string(), "b,c".into(), "say \"hi\"".into()],
            vec!["1".to_string(), "two\nlines".into(), "".into()],
        ]);
        assert_eq!(dialect.delimiter, ',');
        assert_eq!(dialect.line_ending, "\r\n");
        assert!(dialect.final_line_ending);
        assert!(!dialect.quote_all);
    }

    #[test]
    fn writes_back_what_it_read() {
        for text in [
            &b"a,\"b,c\",\"say \"\"hi\"\"\"\r\n1,\"two\nlines\",\r\n"[..],
            b"x;y\n1;2",
            b"\"a\",\"b\"\n\"1\",\"2\"\n",
            b"\xEF\xBB\xBFname,qty\n\xE3\x82\xA2,3\n",
        ] {
            let (records, dialect) = read_csv(text, None);
            assert_eq!(write_csv(&records, &dialect).unwrap(), text, "{}", String::from_utf8_lossy(text));
        }
    }

    #[test]
    fn shift_jis_round_trips_and_refuses_what_it_cannot_hold() {
        let (sjis, _, _) = encoding_rs::SHIFT_JIS.encode("品名,数量\r\nりんご,3\r\n");
        let (records, dialect) = read_csv(&sjis, None);
        assert_eq!(dialect.encoding, CsvEncoding::ShiftJis);
        assert_eq!(records[1][0], "りんご");
        assert_eq!(write_csv(&records, &dialect).unwrap(), sjis.to_vec());
        let emoji = vec![vec!["😀".to_string()]];
        assert!(write_csv(&emoji, &dialect).unwrap_err().contains("U+1F600"));
    }

    #[test]
    fn tsv_and_semicolons_are_found() {
        assert_eq!(read_csv(b"a\tb\tc\n", None).1.delimiter, '\t');
        assert_eq!(read_csv(b"a;b;c\n", None).1.delimiter, ';');
        assert_eq!(read_csv(b"a,b;c\n", None).1.delimiter, ',');
        assert_eq!(read_csv(b"a,b\n", Some('\t')).0, vec![vec!["a,b".to_string()]]);
    }

    #[test]
    fn only_numbers_that_write_back_unchanged_become_numbers() {
        for (field, number) in [("42", Some(42.0)), ("-3.5", Some(-3.5)), ("0.25", Some(0.25)),
                                ("007", None), ("1.50", None), ("1e3", None), ("+1", None),
                                ("1,000", None), ("2024/01/05", None), ("", None), (".", None),
                                ("12345678901234567890", None)] {
            assert_eq!(exact_number(field), number, "{field}");
        }
    }

    #[test]
    fn opens_as_a_workbook_and_saves_back_as_the_same_text() {
        let text = "品名,数量,単価\r\nりんご,3,120\r\nコード,007,1.50\r\n";
        let (xlsx, dialect) = csv_to_xlsx(text.as_bytes(), "売上 2026.csv", None).unwrap();
        let book = parse_xlsx(&xlsx).unwrap();
        assert_eq!(book.sheets[0].name, "売上 2026");
        let cell = |r: usize, c: usize| book.sheets[0].rows[r].cells[c].value.clone();
        assert_eq!(cell(1, 1), CellValue::Number(3.0));
        assert_eq!(cell(2, 1), CellValue::String("007".into()));
        assert_eq!(xlsx_sheet_to_csv(&xlsx, 0, &dialect).unwrap(), text.as_bytes());
    }

    #[test]
    fn ragged_rows_are_written_as_wide_as_the_sheet() {
        let (xlsx, dialect) = csv_to_xlsx(b"a,b,c\n1\n\n2,,3\n", "t.csv", None).unwrap();
        assert_eq!(xlsx_sheet_to_csv(&xlsx, 0, &dialect).unwrap(), b"a,b,c\n1,,\n,,\n2,,3\n");
    }

    #[test]
    fn cells_without_references_sit_in_order_and_iso_dates_are_serials() {
        // As the VS Code Marketplace's report writes a sheet: prefixed names,
        // no `r` on rows or cells, dates as `t="d"`.
        let sheet = concat!(
            r#"<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheetData>"#,
            r#"<x:row><x:c t="str"><x:v>Date(UTC)</x:v></x:c><x:c t="str"><x:v>Page Views</x:v></x:c><x:c t="str"><x:v>Installs</x:v></x:c></x:row>"#,
            r#"<x:row><x:c t="d"><x:v>2026-11-25T00:00:00</x:v></x:c><x:c t="n"><x:v>0</x:v></x:c><x:c t="n"><x:v>18</x:v></x:c></x:row>"#,
            r#"<x:row><x:c t="d"><x:v>2026-11-24T00:00:00</x:v></x:c><x:c/><x:c r="C3" t="n"><x:v>11</x:v></x:c><x:c t="n"><x:v>4</x:v></x:c></x:row>"#,
            r#"</x:sheetData></x:worksheet>"#
        );
        let book = parse_xlsx(&one_sheet_package("Report", sheet).unwrap()).unwrap();
        let records = sheet_records(&book.sheets[0]);
        assert_eq!(records, vec![
            vec!["Date(UTC)".to_string(), "Page Views".into(), "Installs".into(), "".into()],
            vec!["46351".to_string(), "0".into(), "18".into(), "".into()],
            vec!["46350".to_string(), "".into(), "11".into(), "4".into()],
        ]);
    }

    #[test]
    fn an_edit_to_a_sheet_without_references_keeps_every_cell_in_place() {
        let sheet = concat!(
            r#"<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheetData>"#,
            r#"<x:row><x:c t="str"><x:v>a</x:v></x:c><x:c t="str"><x:v>b</x:v></x:c><x:c t="str"><x:v>c</x:v></x:c></x:row>"#,
            r#"<x:row><x:c t="n"><x:v>1</x:v></x:c><x:c t="n"><x:v>2</x:v></x:c><x:c t="n"><x:v>3</x:v></x:c></x:row>"#,
            r#"</x:sheetData></x:worksheet>"#
        );
        let package = one_sheet_package("S", sheet).unwrap();
        let mut editor = XlsxEditor::new(&package).unwrap();
        editor.set_cell_value(0, 2, 1, CellEditValue::Number(20.0));
        editor.set_cell_value(0, 3, 0, CellEditValue::String("new".into()));
        let saved = editor.save().unwrap();
        let book = parse_xlsx(&saved).unwrap();
        assert_eq!(sheet_records(&book.sheets[0]), vec![
            vec!["a".to_string(), "b".into(), "c".into()],
            vec!["1".to_string(), "20".into(), "3".into()],
            vec!["new".to_string(), "".into(), "".into()],
        ]);
    }

    #[test]
    fn general_numbers_keep_fifteen_digits() {
        assert_eq!(general_number(0.1 + 0.2), "0.3");
        assert_eq!(general_number(1240000.0), "1240000");
        assert_eq!(general_number(-2.5), "-2.5");
        assert_eq!(general_number(123456789012345678.0), "123456789012346000");
    }
}
