#![forbid(unsafe_code)]

mod operations;
mod parallel;
mod table;

use std::env;
use std::error::Error;
use std::io::Write;
use std::path::Path;
use std::process::ExitCode;

const MAX_BYTES: u64 = 128 * 1024 * 1024;
const MAX_ROWS: u64 = 1_048_575;
type Result<T> = std::result::Result<T, Box<dyn Error>>;

const USAGE: &str = "rowkeep [--sheet NAME] COMMAND INPUT OUTPUT [arguments]
  convert
  dedup COLUMN (or rowkeep INPUT OUTPUT COLUMN)
  sort COLUMN [asc|desc] [auto|text|number]
  filter COLUMN eq|ne|contains|gt|ge|lt|le VALUE
  vlookup KEY LOOKUP_FILE LOOKUP_KEY RETURN_COLUMN [LOOKUP_SHEET]
  pivot ROW_COLUMN VALUE_COLUMN sum|count|avg|min|max [COLUMN_GROUP]";

fn run() -> Result<()> {
    let args: Vec<_> = env::args_os().skip(1).collect();
    if matches!(args.as_slice(), [help] if help == "--help" || help == "-h") {
        writeln!(std::io::stdout().lock(), "{USAGE}")?;
        return Ok(());
    }
    let (sheet, args) = match args.as_slice() {
        [flag, name, rest @ ..] if flag == "--sheet" => (Some(operations::text(name)?), rest),
        rest => (None, rest),
    };
    let (command, input, output, params) = match args {
        [input, output, key] if input != "convert" => {
            ("dedup", input, output, std::slice::from_ref(key))
        }
        [op, input, output, params @ ..] => (operations::text(op)?, input, output, params),
        _ => return Err(USAGE.into()),
    };
    let (input, output) = (Path::new(input), Path::new(output));
    let source = table::Input::open(input, sheet)?;
    let (total, kept) = operations::apply(source, command, params, output)?;
    if command == "dedup" {
        writeln!(
            std::io::stdout().lock(),
            "Read {total}, kept {kept}, removed {}",
            total - kept
        )?;
    } else {
        writeln!(std::io::stdout().lock(), "Wrote {kept} data rows")?;
    }
    Ok(())
}

fn main() -> ExitCode {
    match run() {
        Ok(()) => ExitCode::SUCCESS,
        Err(error) => {
            eprintln!("rowkeep: {error}");
            ExitCode::FAILURE
        }
    }
}
