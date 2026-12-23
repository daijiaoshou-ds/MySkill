//! Read one worksheet as a bounded-memory row stream for `xl_sql`'s fallback.
//!
//! This helper deliberately knows nothing about SQL, header detection, numeric coercion,
//! caches, or business meaning. Python owns all of those. The binary format is private
//! to `py/exceluse/streamq.py` and versioned by MAGIC + FORMAT_VERSION.

use calamine::{open_workbook, DataRef, Xlsx};
use std::env;
use std::fs::File;
use std::io::{BufWriter, Seek, SeekFrom, Write};
use std::path::PathBuf;
use std::process::ExitCode;

const MAGIC: &[u8; 8] = b"XLSTRM01";
const FORMAT_VERSION: u32 = 1;
const HEADER_BYTES: usize = 48;

// Entry tags. A row is `u32 row_number, u32 payload_bytes, u16 entry_count, entries...`.
// An entry starts with `u16 zero_based_col, u8 tag`.
const TAG_NUMBER: u8 = 0; // little-endian f64 follows
const TAG_STRING: u8 = 1; // little-endian u32 byte_len, then UTF-8 bytes
const TAG_NO_CACHE: u8 = 2; // formula cell without cached value; no payload

struct Options {
    file: PathBuf,
    sheet: String,
    out: PathBuf,
}

fn print_help() {
    println!("xl_stream {}", env!("CARGO_PKG_VERSION"));
    println!("Usage: xl_stream --file <xlsx> --sheet <name> --out <stage-file>");
    println!("Purpose: bounded-memory worksheet reader for Excel Use; not a general CLI.");
}

fn parse_options() -> Result<Options, String> {
    let mut file: Option<PathBuf> = None;
    let mut sheet: Option<String> = None;
    let mut out: Option<PathBuf> = None;
    let mut args = env::args_os().skip(1);
    while let Some(arg) = args.next() {
        match arg.to_str() {
            Some("--help") | Some("-h") => {
                print_help();
                std::process::exit(0);
            }
            Some("--version") | Some("-V") => {
                println!("xl_stream {}", env!("CARGO_PKG_VERSION"));
                std::process::exit(0);
            }
            Some("--file") => file = Some(PathBuf::from(args.next().ok_or("--file needs a path")?)),
            Some("--sheet") => {
                sheet = Some(
                    args.next()
                        .ok_or("--sheet needs a name")?
                        .into_string()
                        .map_err(|_| "--sheet is not valid Unicode")?,
                )
            }
            Some("--out") => out = Some(PathBuf::from(args.next().ok_or("--out needs a path")?)),
            _ => {
                return Err(format!(
                    "unknown argument {:?}; try --help",
                    arg.to_string_lossy()
                ))
            }
        }
    }
    Ok(Options {
        file: file.ok_or("missing --file")?,
        sheet: sheet.ok_or("missing --sheet")?,
        out: out.ok_or("missing --out")?,
    })
}

fn push_number(buf: &mut Vec<u8>, col: u32, value: f64) -> Result<(), String> {
    let col = u16::try_from(col).map_err(|_| format!("column index {col} exceeds xlsx range"))?;
    buf.extend_from_slice(&col.to_le_bytes());
    buf.push(TAG_NUMBER);
    buf.extend_from_slice(&value.to_le_bytes());
    Ok(())
}

fn push_string(buf: &mut Vec<u8>, col: u32, value: &str) -> Result<(), String> {
    let col = u16::try_from(col).map_err(|_| format!("column index {col} exceeds xlsx range"))?;
    let len = u32::try_from(value.len()).map_err(|_| "cell string is too large")?;
    buf.extend_from_slice(&col.to_le_bytes());
    buf.push(TAG_STRING);
    buf.extend_from_slice(&len.to_le_bytes());
    buf.extend_from_slice(value.as_bytes());
    Ok(())
}

fn push_no_cache(buf: &mut Vec<u8>, col: u32) -> Result<(), String> {
    let col = u16::try_from(col).map_err(|_| format!("column index {col} exceeds xlsx range"))?;
    buf.extend_from_slice(&col.to_le_bytes());
    buf.push(TAG_NO_CACHE);
    Ok(())
}

/// Returns true if this value is the empty string (as opposed to a non-empty cached value).
fn is_empty_value(value: &DataRef<'_>) -> bool {
    match value {
        DataRef::Empty => true,
        DataRef::String(s) => s.is_empty(),
        DataRef::SharedString(s) => s.is_empty(),
        _ => false,
    }
}

/// Encode a non-empty value as either a number or UTF-8 string.
///
/// The Python side converts numbers to their canonical decimal spelling before applying
/// the existing `xl_sql` type rules; numeric columns then become REAL exactly as before.
fn encode_value(buf: &mut Vec<u8>, col: u32, value: &DataRef<'_>) -> Result<(), String> {
    match value {
        DataRef::Empty => Ok(()),
        DataRef::Float(x) => push_number(buf, col, *x),
        DataRef::Int(i) => push_number(buf, col, *i as f64),
        DataRef::DateTime(x) => push_number(buf, col, x.as_f64()),
        DataRef::SharedString(s) => push_string(buf, col, s),
        DataRef::String(s) => push_string(buf, col, s),
        DataRef::Bool(b) => push_string(buf, col, if *b { "1" } else { "0" }),
        DataRef::Error(e) => push_string(buf, col, &e.to_string()),
        DataRef::DateTimeIso(s) => push_string(buf, col, s),
        DataRef::DurationIso(s) => push_string(buf, col, s),
    }
}

fn header_bytes(
    max_row: u32,
    max_col: u32,
    cells_seen: u64,
    missing_formula: u64,
    rows_emitted: u64,
) -> Vec<u8> {
    let mut header = Vec::with_capacity(HEADER_BYTES);
    header.extend_from_slice(MAGIC);
    header.extend_from_slice(&FORMAT_VERSION.to_le_bytes());
    header.extend_from_slice(&max_row.to_le_bytes());
    header.extend_from_slice(&max_col.to_le_bytes());
    header.extend_from_slice(&0u32.to_le_bytes());
    header.extend_from_slice(&cells_seen.to_le_bytes());
    header.extend_from_slice(&missing_formula.to_le_bytes());
    header.extend_from_slice(&rows_emitted.to_le_bytes());
    debug_assert_eq!(header.len(), HEADER_BYTES);
    header
}

fn run(opts: &Options) -> Result<(), Box<dyn std::error::Error>> {
    let mut book: Xlsx<_> = open_workbook(&opts.file)?;
    let mut reader = book.worksheet_cells_reader(&opts.sheet)?;
    let out = File::create(&opts.out)?;
    let mut writer = BufWriter::with_capacity(1 << 20, out);
    // Reserve the fixed header; BufWriter flushes it when we later seek on the File.
    writer.write_all(&[0u8; HEADER_BYTES])?;

    let mut row_buf: Vec<u8> = Vec::with_capacity(4096);
    let mut current_row: u32 = 0;
    let mut row_entries: u32 = 0;
    let mut rows_emitted: u64 = 0;
    let mut cells_seen: u64 = 0;
    let mut missing_formula: u64 = 0;
    let mut max_row: u32 = 0;
    let mut max_col: u32 = 0;

    while let Some(record) = reader.next_cell_with_formula_metadata()? {
        let (r0, c0) = record.pos;
        let r = r0 + 1;
        let c = c0 + 1;
        cells_seen += 1;
        if r > max_row {
            max_row = r;
        }
        if c > max_col {
            max_col = c;
        }
        if r != current_row {
            if current_row != 0 && row_entries > 0 {
                writer.write_all(&current_row.to_le_bytes())?;
                writer.write_all(&(row_buf.len() as u32).to_le_bytes())?;
                writer.write_all(&(row_entries as u16).to_le_bytes())?;
                writer.write_all(&row_buf)?;
                rows_emitted += 1;
                row_buf.clear();
                row_entries = 0;
            }
            current_row = r;
        }
        let is_formula = record.formula.is_some();
        if is_empty_value(&record.value) {
            if is_formula {
                push_no_cache(&mut row_buf, c0)?;
                row_entries += 1;
                missing_formula += 1;
            }
        } else {
            encode_value(&mut row_buf, c0, &record.value)?;
            row_entries += 1;
        }
    }
    if current_row != 0 && row_entries > 0 {
        writer.write_all(&current_row.to_le_bytes())?;
        writer.write_all(&(row_buf.len() as u32).to_le_bytes())?;
        writer.write_all(&(row_entries as u16).to_le_bytes())?;
        writer.write_all(&row_buf)?;
        rows_emitted += 1;
    }
    writer.write_all(&0u32.to_le_bytes())?; // trailer: row number zero
    let mut file = writer.into_inner().map_err(|e| e.into_error())?;
    file.seek(SeekFrom::Start(0))?;
    file.write_all(&header_bytes(
        max_row,
        max_col,
        cells_seen,
        missing_formula,
        rows_emitted,
    ))?;
    file.flush()?;
    Ok(())
}

fn main() -> ExitCode {
    let opts = match parse_options() {
        Ok(o) => o,
        Err(e) => {
            eprintln!("xl_stream: {e}");
            return ExitCode::from(2);
        }
    };
    match run(&opts) {
        Ok(()) => ExitCode::SUCCESS,
        Err(e) => {
            eprintln!("xl_stream: {e}");
            ExitCode::from(1)
        }
    }
}
