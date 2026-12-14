use crate::{MAX_BYTES, MAX_ROWS, Result};
use calamine::{DataRef, Reader, Xlsx};
use csv::{ReaderBuilder, StringRecord, Terminator, WriterBuilder};
use rust_xlsxwriter::Workbook;
use std::fs::File;
use std::io::{BufReader, Read, Seek, Write};
use std::path::Path;
use tempfile::NamedTempFile;
use zip::ZipArchive;

pub const MAX_CELLS: usize = 5_000_000;
pub const MAX_COLS: usize = 16_384;
pub const MAX_TEXT: usize = 256 * 1024 * 1024;

#[derive(Clone, Copy, Default)]
pub enum Kind {
    #[default]
    Text,
    Number,
    Boolean,
}

#[derive(Default)]
pub struct Row {
    pub fields: StringRecord,
    // CSV rows need no type metadata. Track only cells that are not text.
    pub typed: Vec<(usize, Kind)>,
}

impl Row {
    pub fn push(&mut self, value: &str, kind: Kind) {
        if !matches!(kind, Kind::Text) {
            self.typed.push((self.fields.len(), kind));
        }
        self.fields.push_field(value);
    }

    pub fn field(&self, index: usize) -> &str {
        self.fields.get(index).unwrap_or_default()
    }

    pub fn kind(&self, index: usize) -> Kind {
        self.typed
            .iter()
            .find(|(i, _)| *i == index)
            .map(|(_, k)| *k)
            .unwrap_or_default()
    }
}

pub struct Input {
    pub header: StringRecord,
    rows: Rows,
}

enum Rows {
    Csv(Box<csv::Reader<std::io::Take<File>>>),
    Sheet(Vec<Row>),
    Packed(crate::parallel::Packed),
}

pub fn xlsx(path: &Path) -> Result<bool> {
    match path.extension().and_then(|s| s.to_str()) {
        Some(s) if s.eq_ignore_ascii_case("xlsx") => Ok(true),
        Some(s) if s.eq_ignore_ascii_case("csv") => Ok(false),
        _ => Err("expected a .csv or .xlsx filename".into()),
    }
}

pub fn input_file(path: &Path) -> Result<File> {
    let file = File::open(path)?;
    let metadata = file.metadata()?;
    if !metadata.is_file() || metadata.len() > MAX_BYTES {
        return Err("expected a regular file up to 128 MiB".into());
    }
    Ok(file)
}

impl Input {
    pub fn open(path: &Path, sheet: Option<&str>) -> Result<Self> {
        let file = input_file(path)?;
        if xlsx(path)? {
            return Self::read_excel(file, sheet);
        }
        if sheet.is_some() {
            return Err("sheet selection requires XLSX input".into());
        }
        let mut reader = ReaderBuilder::new()
            .buffer_capacity(128 * 1024)
            .from_reader(file.take(MAX_BYTES + 1));
        let header = reader.headers()?.clone();
        let width = header.len();
        if width == 0 || width > MAX_COLS {
            return Err("missing or oversized header".into());
        }
        Ok(Self {
            header,
            rows: Rows::Csv(Box::new(reader)),
        })
    }

    pub fn visit(self, mut action: impl FnMut(&mut Row) -> Result<()>) -> Result<usize> {
        match self.rows {
            Rows::Packed(sheet) => sheet.visit(action),
            Rows::Csv(mut reader) => {
                let mut row = Row::default();
                let mut total = 0;
                while reader.read_record(&mut row.fields)? {
                    total += 1;
                    if total > MAX_ROWS as usize {
                        return Err("exceeded 1,048,575 data rows".into());
                    }
                    row.typed.clear();
                    action(&mut row)?;
                }
                if reader.position().byte() > MAX_BYTES {
                    return Err("input grew beyond 128 MiB".into());
                }
                Ok(total)
            }
            Rows::Sheet(mut rows) => {
                for row in &mut rows {
                    action(row)?;
                }
                Ok(rows.len())
            }
        }
    }

    pub fn collect(self) -> Result<Vec<Row>> {
        if let Rows::Sheet(rows) = self.rows {
            return Ok(rows);
        }
        let limit = MAX_CELLS / self.header.len();
        let mut rows = Vec::new();
        self.visit(|row| {
            if rows.len() >= limit {
                return Err("table exceeds cell limit".into());
            }
            rows.push(std::mem::take(row));
            Ok(())
        })?;
        Ok(rows)
    }

    fn read_excel(mut file: File, sheet: Option<&str>) -> Result<Self> {
        // Bound archive metadata before the workbook reader visits individual parts.
        {
            let mut archive = ZipArchive::new(&mut file)?;
            if archive.len() > 4096 {
                return Err("too many workbook parts".into());
            }
            let mut budget = MAX_TEXT as u64;
            for i in 0..archive.len() {
                let part = archive.by_index_raw(i)?;
                budget = budget
                    .checked_sub(part.size())
                    .ok_or("workbook exceeds 256 MiB expanded")?;
            }
        }
        if let Some((header, sheet)) = crate::parallel::read(&mut file, sheet) {
            return Ok(Self {
                header,
                rows: Rows::Packed(sheet),
            });
        }
        file.rewind()?;
        let mut book = Xlsx::new(BufReader::new(file))?;
        let names = book.sheet_names();
        let name = sheet
            .or_else(|| names.first().map(String::as_str))
            .ok_or("no worksheets")?;
        let mut cells = book.worksheet_cells_reader(name)?;
        let mut rows = Vec::new();
        let mut row = Row::default();
        let mut current = 0;
        let mut width = 0;
        let mut remaining = MAX_TEXT;
        while let Some(cell) = cells.next_cell()? {
            let (r, c) = cell.get_position();
            let column = usize::try_from(c)?;
            if matches!(cell.get_value(), DataRef::Empty) {
                continue;
            }
            if r < current || u64::from(r) > MAX_ROWS || column >= MAX_COLS {
                return Err("invalid cell coordinates".into());
            }
            if r != current {
                if current == 0 {
                    width = row.fields.len();
                    if width == 0 {
                        return Err("expected headers in row 1".into());
                    }
                }
                if rows.len() + 1 > MAX_CELLS / width {
                    return Err("worksheet exceeds cell limit".into());
                }
                rows.push(std::mem::take(&mut row));
                current = r;
            }
            if column < row.fields.len() || (r > 0 && column >= width) {
                return Err("unordered cell or data outside header".into());
            }
            while row.fields.len() < column {
                row.fields.push_field("");
            }
            match cell.get_value() {
                DataRef::SharedString(s) => row.push(s, Kind::Text),
                DataRef::String(s) | DataRef::DateTimeIso(s) | DataRef::DurationIso(s) => {
                    row.push(s, Kind::Text)
                }
                DataRef::Int(n) => row.push(&n.to_string(), Kind::Number),
                DataRef::Float(n) if n.is_finite() => row.push(&n.to_string(), Kind::Number),
                DataRef::DateTime(v) => row.push(&v.as_f64().to_string(), Kind::Number),
                DataRef::Bool(v) => row.push(if *v { "TRUE" } else { "FALSE" }, Kind::Boolean),
                DataRef::Error(e) => row.push(&e.to_string(), Kind::Text),
                _ => return Err("unsupported or non-finite cell".into()),
            }
            remaining = remaining
                .checked_sub(row.field(column).len())
                .ok_or("too much worksheet text")?;
        }
        rows.push(row);
        let mut rows = rows.into_iter();
        let header = rows.next().ok_or("missing header")?.fields;
        if header.is_empty() {
            return Err("missing header".into());
        }
        let rows = rows
            .map(|mut row| {
                while row.fields.len() < header.len() {
                    row.fields.push_field("");
                }
                row
            })
            .collect();
        Ok(Self {
            header,
            rows: Rows::Sheet(rows),
        })
    }
}

pub fn write_table(
    path: &Path,
    header: &StringRecord,
    produce: impl FnOnce(&mut dyn FnMut(&Row) -> Result<()>) -> Result<usize>,
) -> Result<(usize, usize)> {
    let mut kept = 0;
    let total;
    let mut staged = NamedTempFile::new_in(path.parent().ok_or("expected output path")?)?;
    if xlsx(path)? {
        let mut workbook = Workbook::new();
        workbook.set_zip_compression_level(3);
        let sheet = workbook.add_worksheet_with_constant_memory()?;
        for (c, value) in header.iter().enumerate() {
            sheet.write_string(0, u16::try_from(c)?, value)?;
        }
        total = produce(&mut |row| {
            kept += 1;
            let r = u32::try_from(kept)?;
            let mut typed = row.typed.iter().peekable();
            for (j, value) in row.fields.iter().enumerate() {
                let c = u16::try_from(j)?;
                let kind = typed
                    .next_if(|(index, _)| *index == j)
                    .map(|(_, kind)| *kind)
                    .unwrap_or_default();
                match kind {
                    Kind::Number => sheet.write_number(r, c, value.parse::<f64>()?)?,
                    Kind::Boolean => sheet.write_boolean(r, c, value == "TRUE")?,
                    Kind::Text => sheet.write_string(r, c, value)?,
                };
            }
            Ok(())
        })?;
        workbook.save_to_writer(&mut staged)?;
    } else {
        staged.write_all(b"\xef\xbb\xbf")?;
        let mut writer = WriterBuilder::new()
            .buffer_capacity(128 * 1024)
            .terminator(Terminator::CRLF)
            .from_writer(&mut staged);
        writer.write_byte_record(header.as_byte_record())?;
        total = produce(&mut |row| {
            writer.write_byte_record(row.fields.as_byte_record())?;
            kept += 1;
            Ok(())
        })?;
        writer.flush()?;
    }
    staged.persist_noclobber(path)?;
    Ok((total, kept))
}
