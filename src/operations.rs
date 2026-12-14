use crate::table::{Input, Kind, MAX_CELLS, MAX_COLS, MAX_TEXT, Row, write_table};
use crate::{Result, USAGE};
use csv::StringRecord;
use std::collections::{BTreeMap, HashMap, HashSet};
use std::ffi::OsString;
use std::io::{BufWriter, Write};
use std::path::Path;
use tempfile::NamedTempFile;

pub fn text(arg: &OsString) -> Result<&str> {
    arg.to_str().ok_or_else(|| "expected UTF-8 argument".into())
}

pub fn column_index(header: &StringRecord, name: &str) -> Result<usize> {
    if name.is_empty() {
        return Err("empty column name".into());
    }
    let mut matches = header.iter().enumerate().filter(|(_, s)| *s == name);
    let (index, _) = matches
        .next()
        .ok_or_else(|| format!("missing column {name:?}"))?;
    if matches.next().is_some() {
        return Err(format!("ambiguous column {name:?}").into());
    }
    Ok(index)
}

fn number(value: &str) -> Result<f64> {
    let n = value.parse::<f64>()?;
    if n.is_finite() {
        Ok(n)
    } else {
        Err("non-finite number".into())
    }
}

fn folded<'a>(buffer: &'a mut String, value: &str) -> &'a str {
    buffer.clear();
    buffer.push_str(value);
    buffer.make_ascii_lowercase();
    buffer
}

pub fn apply(
    data: Input,
    command: &str,
    args: &[OsString],
    output: &Path,
) -> Result<(usize, usize)> {
    let mut header = data.header.clone();
    let col = |name: &OsString| column_index(&header, text(name)?);
    match (command, args) {
        ("convert", []) => write_table(output, &header, |emit| data.visit(|row| emit(row))),
        ("dedup", [key]) => {
            let i = col(key)?;
            let mut seen = HashSet::new();
            let mut scratch = String::new();
            write_table(output, &header, |emit| {
                data.visit(|row| {
                    let value = folded(&mut scratch, row.field(i));
                    if !seen.contains(value) {
                        seen.insert(value.to_owned());
                        emit(row)?;
                    }
                    Ok(())
                })
            })
        }
        ("sort", [key, opts @ ..]) if opts.len() <= 2 => {
            let i = col(key)?;
            let desc = match opts.first().map(text).transpose()?.unwrap_or("asc") {
                "desc" => true,
                "asc" => false,
                _ => return Err(USAGE.into()),
            };
            let mode = opts.get(1).map(text).transpose()?.unwrap_or("auto");
            if !matches!(mode, "number" | "auto" | "text") {
                return Err(USAGE.into());
            }
            sort(data, output, i, desc, mode)
        }
        ("filter", [key, op, value]) => {
            let i = col(key)?;
            let (op, value) = (text(op)?, text(value)?);
            let threshold = match op {
                "gt" | "ge" | "lt" | "le" => number(value)?,
                "eq" | "ne" | "contains" => 0.0,
                _ => return Err(USAGE.into()),
            };
            let needle = value.to_ascii_lowercase();
            write_table(output, &header, |emit| {
                data.visit(|row| {
                    let s = row.field(i);
                    let keep = match op {
                        "eq" | "ne" => s.eq_ignore_ascii_case(value) == (op == "eq"),
                        "contains" => s.to_ascii_lowercase().contains(&needle),
                        _ if s.is_empty() => false,
                        "gt" => number(s)? > threshold,
                        "ge" => number(s)? >= threshold,
                        "lt" => number(s)? < threshold,
                        _ => number(s)? <= threshold,
                    };
                    if keep {
                        emit(row)?;
                    }
                    Ok(())
                })
            })
        }
        ("vlookup", [key, file, lookup_key, ret, opts @ ..]) if opts.len() <= 1 => {
            let i = col(key)?;
            let other = Input::open(Path::new(file), opts.first().map(text).transpose()?)?;
            let j = column_index(&other.header, text(lookup_key)?)?;
            let k = column_index(&other.header, text(ret)?)?;
            let ret = text(ret)?;
            if header.len() >= MAX_COLS {
                return Err("lookup result too wide".into());
            }
            if header.iter().any(|s| s == ret) {
                return Err("return column already exists in input".into());
            }
            let other = other.collect()?;
            let mut index = HashMap::new();
            for row in &other {
                index
                    .entry(row.field(j).to_ascii_lowercase())
                    .or_insert(row);
            }
            header.push_field(ret);
            let mut budget = MAX_TEXT;
            let mut scratch = String::new();
            write_table(output, &header, |emit| {
                data.visit(|row| {
                    let (value, kind) = match index.get(folded(&mut scratch, row.field(i))) {
                        Some(found) => (found.field(k), found.kind(k)),
                        None => ("#N/A", Kind::Text),
                    };
                    budget = budget
                        .checked_sub(value.len())
                        .ok_or("lookup output too large")?;
                    row.push(value, kind);
                    emit(row)
                })
            })
        }
        ("pivot", [group, value, op, opts @ ..]) if opts.len() <= 1 => {
            let (i, j, k) = (col(group)?, col(value)?, opts.first().map(col).transpose()?);
            pivot(data, i, j, k, text(op)?, output)
        }
        _ => Err(USAGE.into()),
    }
}

#[derive(Default)]
struct Aggregate {
    value: f64,
    count: u32,
}

fn pivot(
    data: Input,
    group: usize,
    value: usize,
    axis: Option<usize>,
    op: &str,
    output: &Path,
) -> Result<(usize, usize)> {
    let group_name = data.header.get(group).ok_or("missing group")?.to_owned();
    let value_name = data
        .header
        .get(value)
        .ok_or("missing value column")?
        .to_owned();
    let label = match op {
        "sum" => "Sum",
        "count" => "Count",
        "avg" => "Average",
        "min" => "Min",
        "max" => "Max",
        _ => return Err(USAGE.into()),
    };
    let mut columns = BTreeMap::new();
    let mut groups = BTreeMap::new();
    let total = data.visit(|row| {
        let key = row.field(group);
        let column = axis.map(|c| row.field(c)).unwrap_or("");
        let col_key = column.to_ascii_lowercase();
        if !columns.contains_key(&col_key) {
            if columns.len() >= MAX_COLS - 1 {
                return Err("too many pivot columns".into());
            }
            columns.insert(col_key.clone(), column.to_owned());
        }
        let (_, buckets) = groups
            .entry(key.to_ascii_lowercase())
            .or_insert_with(|| (key.to_owned(), HashMap::new()));
        let agg = buckets.entry(col_key).or_insert_with(Aggregate::default);
        let s = row.field(value);
        if s.is_empty() {
            return Ok(());
        }
        let n = if op == "count" { 1.0 } else { number(s)? };
        agg.value = match op {
            "min" if agg.count > 0 => agg.value.min(n),
            "max" if agg.count > 0 => agg.value.max(n),
            "min" | "max" => n,
            _ => agg.value + n,
        };
        if !agg.value.is_finite() {
            return Err("pivot overflow".into());
        }
        agg.count += 1;
        Ok(())
    })?;
    if groups.len() > MAX_CELLS / (columns.len() + 1) {
        return Err("pivot result too large".into());
    }
    let mut header = StringRecord::new();
    header.push_field(&group_name);
    if axis.is_none() {
        header.push_field(&format!("{label} of {value_name}"));
    } else {
        for name in columns.values() {
            header.push_field(name);
        }
    }
    write_table(output, &header, |emit| {
        for (_, (key, buckets)) in groups {
            let mut row = Row::default();
            row.push(&key, Kind::Text);
            for name in columns.keys() {
                match buckets.get(name) {
                    Some(a) if a.count > 0 || matches!(op, "sum" | "count") => {
                        let n = if op == "avg" {
                            a.value / f64::from(a.count)
                        } else {
                            a.value
                        };
                        row.push(&n.to_string(), Kind::Number);
                    }
                    _ => row.push("", Kind::Text),
                }
            }
            emit(&row)?;
        }
        Ok(total)
    })
}

// Pack cells together so sorting moves only keys and row offsets.
// Cell types are retained separately for typed workbook output.
fn sort(
    data: Input,
    output: &Path,
    column: usize,
    desc: bool,
    mode: &str,
) -> Result<(usize, usize)> {
    let header = data.header.clone();
    let width = header.len();
    let mut fields = StringRecord::new();
    let mut types = Vec::new();
    let mut keys = StringRecord::new();
    let mut offsets = Vec::new();
    let to_csv = !crate::table::xlsx(output)?;
    let mut csv = csv::WriterBuilder::new()
        .terminator(csv::Terminator::CRLF)
        .from_writer(Vec::new());
    if to_csv {
        csv.write_byte_record(header.as_byte_record())?;
        csv.flush()?;
        offsets.push(csv.get_ref().len());
    }
    let mut order = Vec::new();
    let mut numeric = mode != "text";
    let total = data.visit(|row| {
        if order.len() >= MAX_CELLS / width {
            return Err("sort exceeds cell limit".into());
        }
        let key = row.field(column);
        let n = if !numeric || key.is_empty() {
            f64::INFINITY
        } else {
            match number(key) {
                Ok(n) => {
                    if desc {
                        -n
                    } else {
                        n
                    }
                }
                Err(_) if mode == "auto" => {
                    numeric = false;
                    0.0
                }
                Err(e) => return Err(e),
            }
        };
        if mode != "number" {
            keys.push_field(key);
        }
        order.push((n, order.len()));
        if to_csv {
            // Serialize in input order while the row is hot. Sorting moves only offsets.
            csv.write_byte_record(row.fields.as_byte_record())?;
            csv.flush()?;
            offsets.push(csv.get_ref().len());
        } else {
            for s in row.fields.iter() {
                fields.push_field(s);
            }
            types.push(std::mem::take(&mut row.typed));
        }
        Ok(())
    })?;
    if numeric {
        order.sort_unstable_by(|(a, i), (b, j)| {
            a.partial_cmp(b)
                .unwrap_or(std::cmp::Ordering::Equal)
                .then(i.cmp(j))
        });
    } else if desc {
        // Preserve order within ties, including blank cells.
        order.sort_by_cached_key(|(_, start)| {
            let key = keys.get(*start).unwrap_or_default();
            (key.is_empty(), std::cmp::Reverse(key.to_ascii_lowercase()))
        });
    } else {
        order.sort_by_cached_key(|(_, start)| {
            let key = keys.get(*start).unwrap_or_default();
            (key.is_empty(), key.to_ascii_lowercase())
        });
    }
    if to_csv {
        let bytes = csv.get_ref();
        let mut staged = NamedTempFile::new_in(output.parent().ok_or("expected output path")?)?;
        {
            let mut writer = BufWriter::with_capacity(128 * 1024, &mut staged);
            writer.write_all(b"\xef\xbb\xbf")?;
            let end = *offsets.first().ok_or("missing header offset")?;
            writer.write_all(bytes.get(..end).ok_or("invalid header offset")?)?;
            for (_, index) in order {
                let [start, end] = offsets.get(index..index + 2).ok_or("invalid sort index")?
                else {
                    return Err("missing row".into());
                };
                writer.write_all(bytes.get(*start..*end).ok_or("invalid sort offsets")?)?;
            }
            writer.flush()?;
        }
        staged.persist_noclobber(output)?;
        return Ok((total, total));
    }
    write_table(output, &header, |emit| {
        let mut row = Row::default();
        for (_, index) in order {
            let start = index * width;
            row.fields.clear();
            for index in start..start + width {
                row.fields
                    .push_field(fields.get(index).ok_or("invalid sort offset")?);
            }
            row.typed = std::mem::take(types.get_mut(index).ok_or("invalid sort offset")?);
            emit(&row)?;
        }
        Ok(total)
    })
}
