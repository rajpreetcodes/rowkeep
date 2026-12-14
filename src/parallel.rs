//! Fast path for rectangular, unstyled worksheet data. Any unsupported
//! representation returns None before output begins, so Calamine can read it.
use crate::table::{Kind, MAX_CELLS, MAX_COLS, MAX_TEXT, Row};
use crate::{MAX_ROWS, Result};
use csv::StringRecord;
use quick_xml::{
    Reader,
    events::{BytesStart, Event},
};
use std::fs::File;
use std::io::{Cursor, Read, Seek};
use std::thread;
use zip::ZipArchive;

#[cfg(test)]
mod tests;

const MIB: usize = 1024 * 1024;
type Archive<'a> = ZipArchive<Cursor<&'a [u8]>>;

pub struct Packed {
    width: usize,
    parts: Vec<Part>,
}

struct Part {
    fields: StringRecord,
    kinds: Vec<Kind>,
    first: u32,
    last: u32,
}

impl Packed {
    pub fn visit(self, mut action: impl FnMut(&mut Row) -> Result<()>) -> Result<usize> {
        let mut row = Row::default();
        let mut count = 0;
        for part in self.parts {
            for (s, kind) in part.fields.iter().zip(part.kinds) {
                row.push(s, kind);
                if row.fields.len() == self.width {
                    action(&mut row)?;
                    count += 1;
                    row.fields.clear();
                    row.typed.clear();
                }
            }
        }
        Ok(count)
    }
}

fn attr(e: &BytesStart<'_>, name: &str) -> Option<String> {
    let value = e.try_get_attribute(name).ok()??;
    Some(quick_xml::escape::unescape(&value.value).ok()?.into_owned())
}

fn part(zip: &mut Archive<'_>, name: &str, limit: usize) -> Option<String> {
    let file = zip.by_name(name).ok()?;
    let size = usize::try_from(file.size()).ok()?;
    if size > limit {
        return None;
    }
    let mut s = String::with_capacity(size);
    file.take((size + 1) as u64).read_to_string(&mut s).ok()?;
    (s.len() == size).then_some(s)
}

// Resolve the selected sheet by relationship, not by its position in the ZIP.
fn sheet_path(zip: &mut Archive<'_>, requested: Option<&str>) -> Option<String> {
    let workbook = part(zip, "xl/workbook.xml", MIB)?;
    let mut reader = Reader::from_str(&workbook);
    let id = loop {
        match reader.read_event().ok()? {
            Event::Empty(e) if e.name().as_ref() == "sheet" => {
                let name = attr(&e, "name")?;
                if requested.is_none_or(|wanted| wanted == name) {
                    break attr(&e, "r:id")?;
                }
            }
            Event::Start(e) if e.name().as_ref() == "sheet" => return None,
            Event::Eof | Event::DocType(_) => return None,
            _ => {}
        }
    };
    let rels = part(zip, "xl/_rels/workbook.xml.rels", MIB)?;
    let mut reader = Reader::from_str(&rels);
    loop {
        match reader.read_event().ok()? {
            Event::Empty(e) if e.name().as_ref() == "Relationship" && attr(&e, "Id")? == id => {
                let target = attr(&e, "Target")?;
                if !attr(&e, "Type")?.ends_with("/worksheet")
                    || e.try_get_attribute("TargetMode").ok()?.is_some()
                {
                    return None;
                }
                let name = target.strip_prefix("/xl/").unwrap_or(&target);
                return (name.starts_with("worksheets/") && !name.contains(".."))
                    .then(|| format!("xl/{name}"));
            }
            Event::Eof | Event::DocType(_) => return None,
            _ => {}
        }
    }
}

pub fn read(file: &mut File, sheet: Option<&str>) -> Option<(StringRecord, Packed)> {
    let workers = match std::env::var("ROWKEEP_XLSX_THREADS") {
        Ok(v) => v.parse::<usize>().ok()?.min(8),
        Err(_) => thread::available_parallelism().ok()?.get().min(6),
    };
    read_with_workers(file, sheet, workers)
}

fn read_with_workers(
    file: &mut File,
    sheet: Option<&str>,
    workers: usize,
) -> Option<(StringRecord, Packed)> {
    let len = usize::try_from(file.metadata().ok()?.len()).ok()?;
    if workers == 0 || !(64 * 1024..=32 * MIB).contains(&len) {
        return None;
    }
    file.rewind().ok()?;
    let mut bytes = vec![0; len];
    file.read_exact(&mut bytes).ok()?;
    let mut zip = ZipArchive::new(Cursor::new(bytes.as_slice())).ok()?;
    let path = sheet_path(&mut zip, sheet)?;
    let mut other = zip.clone();
    let (xml, strings) = thread::scope(|scope| {
        let mut load = move || shared(&part(&mut other, "xl/sharedStrings.xml", 16 * MIB)?);
        if workers == 1 {
            return Some((part(&mut zip, &path, 64 * MIB)?, load()?));
        }
        let job = thread::Builder::new().spawn_scoped(scope, load).ok()?;
        let xml = part(&mut zip, &path, 64 * MIB);
        Some((xml?, job.join().ok()??))
    })?;
    parse(&xml, &strings, workers)
}

fn take<'a>(input: &mut &'a str, delimiter: &str) -> Option<&'a str> {
    let (value, tail) = input.split_once(delimiter)?;
    *input = tail;
    Some(value)
}

fn consume(input: &mut &str, prefix: &str) -> Option<()> {
    *input = input.strip_prefix(prefix)?;
    Some(())
}

fn shared(xml: &str) -> Option<StringRecord> {
    let mut xml = xml.trim().strip_suffix("</sst>")?;
    let prefix = take(&mut xml, "<sst ")?;
    if prefix.contains("<!") {
        return None;
    }
    take(&mut xml, ">")?;
    let mut strings = StringRecord::with_capacity(xml.len() / 2, xml.len() / 24);
    while !xml.is_empty() {
        if xml.starts_with("<si><t xml:space=\"preserve\">") {
            consume(&mut xml, "<si><t xml:space=\"preserve\">")?;
        } else {
            consume(&mut xml, "<si><t>")?;
        }
        let (s, end) = xml.split_once('<')?;
        xml = end.strip_prefix("/t></si>")?;
        if s.contains('\r') || s.contains("_x") || strings.len() >= MAX_CELLS {
            return None;
        }
        if s.contains('&') {
            strings.push_field(&quick_xml::escape::unescape(s).ok()?);
        } else {
            strings.push_field(s);
        }
    }
    Some(strings)
}

fn read_row(
    input: &mut &str,
    strings: &StringRecord,
    out: &mut Part,
    remaining: &mut usize,
    max_width: usize,
) -> Option<usize> {
    consume(input, "<row r=\"")?;
    let digits = take(input, "\"")?;
    let number = digits.parse::<u32>().ok()?;
    if number <= out.last || u64::from(number) > MAX_ROWS + 1 {
        return None;
    }
    if out.first == 0 {
        out.first = number;
    }
    out.last = number;
    if input.starts_with(" spans=\"") {
        consume(input, " spans=\"")?;
        if !take(input, "\"")?
            .bytes()
            .all(|b| b.is_ascii_digit() || b == b':')
        {
            return None;
        }
    }
    consume(input, ">")?;
    let mut col = 0;
    while !input.starts_with("</row>") {
        consume(input, "<c r=\"")?;
        let address = take(input, "\"")?.strip_suffix(digits)?;
        if address.len() > 3 || col >= max_width {
            return None;
        }
        let mut index = 0;
        for b in address.bytes() {
            if !b.is_ascii_uppercase() {
                return None;
            }
            index = index * 26 + usize::from(b - b'A' + 1);
        }
        col += 1;
        if col != index {
            return None;
        }
        let shared = input.starts_with(" t=\"s\"");
        let boolean = input.starts_with(" t=\"b\"");
        if boolean {
            consume(input, " t=\"b\"")?;
        }
        if shared {
            consume(input, " t=\"s\"")?;
        }
        consume(input, "><v>")?;
        let (raw, tail) = input.split_once('<')?;
        *input = tail.strip_prefix("/v></c>")?;
        let (value, kind) = if shared {
            (strings.get(raw.parse::<usize>().ok()?)?, Kind::Text)
        } else if boolean {
            (
                match raw {
                    "0" => "FALSE",
                    "1" => "TRUE",
                    _ => return None,
                },
                Kind::Boolean,
            )
        } else {
            // Canonical integers exactly representable in Excel's f64 bypass formatting.
            let n = raw.strip_prefix('-').unwrap_or(raw);
            if n.is_empty()
                || n.len() > 15
                || (n.starts_with('0') && n.len() > 1)
                || !n.bytes().all(|b| b.is_ascii_digit())
            {
                let value = raw.parse::<f64>().ok()?;
                if !value.is_finite() {
                    return None;
                }
                let s = value.to_string();
                *remaining = remaining.checked_sub(s.len())?;
                out.fields.push_field(&s);
                out.kinds.push(Kind::Number);
                continue;
            }
            (raw, Kind::Number)
        };
        *remaining = remaining.checked_sub(value.len())?;
        out.fields.push_field(value);
        out.kinds.push(kind);
    }
    consume(input, "</row>")?;
    Some(col)
}

fn decode(mut text: &str, strings: &StringRecord, width: usize, workers: usize) -> Option<Part> {
    let mut batch = Part {
        fields: StringRecord::with_capacity(text.len() / 5, text.len() / 38),
        kinds: Vec::with_capacity(text.len() / 38),
        first: 0,
        last: 0,
    };
    let mut remaining = MAX_TEXT / workers;
    while !text.is_empty() {
        if batch.kinds.len() + width > MAX_CELLS / workers
            || read_row(&mut text, strings, &mut batch, &mut remaining, width)? != width
        {
            return None;
        }
    }
    Some(batch)
}

fn parse(xml: &str, strings: &StringRecord, workers: usize) -> Option<(StringRecord, Packed)> {
    let (prefix, body) = xml.split_once("<sheetData>")?;
    let (mut body, tail) = body.rsplit_once("</sheetData>")?;
    if prefix.contains("<!")
        || !prefix.contains("<worksheet ")
        || !tail.trim_end().ends_with("</worksheet>")
        || tail.contains("<sheetData")
    {
        return None;
    }
    let mut header = Part {
        fields: StringRecord::new(),
        kinds: Vec::new(),
        first: 0,
        last: 0,
    };
    let mut remaining = MAX_TEXT;
    let width = read_row(&mut body, strings, &mut header, &mut remaining, MAX_COLS)?;
    if header.first != 1 || width == 0 || body.is_empty() {
        return None;
    }
    let workers = workers.min(1 + body.len() / (256 * 1024));
    let mut slices = Vec::new();
    let mut start = 0;
    for i in 1..workers {
        let offset = body.len() * i / workers;
        let end = offset + body.get(offset..)?.find("</row>")? + 6;
        if end <= start || end >= body.len() {
            return None;
        }
        slices.push(body.get(start..end)?);
        start = end;
    }
    let parts = thread::scope(|scope| {
        let mut jobs = Vec::new();
        for slice in slices {
            jobs.push(
                thread::Builder::new()
                    .spawn_scoped(scope, move || decode(slice, strings, width, workers))
                    .ok()?,
            );
        }
        let last = decode(body.get(start..)?, strings, width, workers);
        let mut parts = Vec::new();
        for job in jobs {
            parts.push(job.join().ok()??);
        }
        parts.push(last?);
        Some(parts)
    })?;
    let mut previous = 1;
    for p in &parts {
        if p.first <= previous || p.fields.len() != p.kinds.len() {
            return None;
        }
        remaining = remaining.checked_sub(p.fields.as_slice().len())?;
        previous = p.last;
    }
    Some((header.fields, Packed { width, parts }))
}
