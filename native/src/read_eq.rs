//! Read/equality port A (read design memo v2, sections 4-6): the engine side.
//!
//! The same engine as the python-calamine 0.7.0 binding the loader uses: calamine
//! 0.35.0, Xlsx reader, opened from the path (python-calamine's load_workbook(path) is
//! calamine's open_workbook_auto, which picks the Xlsx reader for .xlsx/.xlsm; R1 probe).
//! Nothing here touches Python. Every answer is either exact (the same verdict / text the
//! Python oracle gives) or NotSure(code), after which Python decides (refuse on doubt).
//!
//! Cell rules (memo 5.1, 5.3): every stored cell of every file of a sheet is classified
//! first; any refusal makes the whole sheet NOT_SURE (the Python path then goes to openpyxl
//! for that file and sheet, whose matrix can differ). Dates: conversion is calamine's own
//! ExcelDateTime::as_datetime / as_duration; the Python class is chosen from the serial
//! before rounding (hypothesis H-D): serial < 1 -> time, integral -> date, otherwise
//! datetime; duration formats -> timedelta. Ambiguous zones are refused.
use std::fs;
use std::io::{Cursor, Read};
use std::sync::Arc;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicUsize, Ordering};
use std::time::SystemTime;

use calamine::{Data, DataRef, ExcelDateTime, Reader, SheetType, Xlsx};
use chrono::{Datelike, NaiveDate, Timelike};

/// Refusal with its rule code (memo 9 / 5.1 / 5.3 / 6.2).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct NotSure(pub &'static str);

/// Live Book objects (open readers), for the handle hygiene tests (memo 6.1).
pub static OPEN_READERS: AtomicUsize = AtomicUsize::new(0);

pub const MS_DAY: i64 = 86_400_000;
/// Non-duration serials at or above this are refused in both date systems (memo 5.3 D.range).
const SERIAL_LIMIT: f64 = 2_950_000.0;
/// Durations whose rounded value reaches this many days are refused (memo 5.3).
const DURATION_DAYS_LIMIT: i64 = 2_000_000;
/// 2^63 as f64: integral floats with |v| >= this are refused (F.big_int).
const TWO_POW_63: f64 = 9_223_372_036_854_775_808.0;

// ── files ───────────────────────────────────────────────────────────────────

/// File identity taken when a workbook is opened (memo 6.1, R.changed).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Snapshot {
    len: u64,
    modified: Option<SystemTime>,
    created: Option<SystemTime>,
}

fn snapshot(p: &Path) -> std::io::Result<Snapshot> {
    let m = fs::metadata(p)?;
    Ok(Snapshot { len: m.len(), modified: m.modified().ok(), created: m.created().ok() })
}

/// True for .xlsx / .xlsm (case-insensitive), the only extensions read natively (RD7).
pub fn native_ext(p: &Path) -> bool {
    match p.extension().and_then(|e| e.to_str()) {
        Some(e) => {
            let e = e.to_ascii_lowercase();
            e == "xlsx" || e == "xlsm"
        }
        None => false,
    }
}

/// One opened workbook: the Xlsx reader over an in-memory copy of the file, its sheet
/// names and types in workbook order (calamine metadata, = python-calamine's sheet_names),
/// and the file snapshot. The file itself is read once (std::fs::read: read-only, Windows
/// share mode read|write|delete) and closed at once, so no handle stays open while the
/// handle lives: the app's own save and Excel can replace the file (R5 finding: an open
/// handle makes os.replace onto that file fail on Windows).
pub struct Book {
    path: PathBuf,
    snap: Snapshot,
    bytes: Arc<[u8]>,
    xlsx: Xlsx<Cursor<Arc<[u8]>>>,
    names: Vec<String>,
    types: Vec<SheetType>,
}

impl Drop for Book {
    fn drop(&mut self) {
        OPEN_READERS.fetch_sub(1, Ordering::SeqCst);
    }
}

impl Book {
    pub fn open(p: &Path) -> Result<Book, NotSure> {
        if !native_ext(p) {
            return Err(NotSure("R.ext"));
        }
        let before = snapshot(p).map_err(|_| NotSure("R.open"))?;
        let bytes: Arc<[u8]> = fs::read(p).map_err(|_| NotSure("R.open"))?.into();
        let xlsx = Xlsx::new(Cursor::new(Arc::clone(&bytes))).map_err(|_| NotSure("R.open"))?;
        let meta = xlsx.sheets_metadata();
        let names: Vec<String> = meta.iter().map(|s| s.name.clone()).collect();
        let types: Vec<SheetType> = meta.iter().map(|s| s.typ).collect();
        OPEN_READERS.fetch_add(1, Ordering::SeqCst);
        let book = Book { path: p.to_path_buf(), snap: before, bytes, xlsx, names, types };
        // The file must not have changed while it was being opened.
        if snapshot(p).ok() != Some(before) { return Err(NotSure("R.open")); }
        Ok(book)
    }

    /// R.changed when the file on disk is no longer the one that was opened (memo 6.1).
    pub fn check_unchanged(&self) -> Result<(), NotSure> {
        match snapshot(&self.path) {
            Ok(s) if s == self.snap => {
                let changed = |_| NotSure("R.changed");
                let mut file = fs::File::open(&self.path).map_err(changed)?;
                let mut buf = [0u8; 65536];
                for chunk in self.bytes.chunks(buf.len()) {
                    file.read_exact(&mut buf[..chunk.len()]).map_err(changed)?;
                    if &buf[..chunk.len()] != chunk { return Err(NotSure("R.changed")); }
                }
                if file.read(&mut buf[..1]).map_err(changed)? != 0 {
                    return Err(NotSure("R.changed"));
                }
                Ok(())
            },
            _ => Err(NotSure("R.changed")),
        }
    }

    #[cfg_attr(not(feature = "test-hooks"), allow(dead_code))] // read_probe (test variant)
    pub fn sheet_names(&self) -> &[String] {
        &self.names
    }

    #[cfg_attr(not(feature = "test-hooks"), allow(dead_code))] // read_probe (test variant)
    pub fn sheet_type(&self, i: usize) -> SheetType {
        self.types[i]
    }

    /// Sheet resolution of _load_values_calamine (memo 5.4): None -> first name (or none);
    /// an exact, case-sensitive match; otherwise none (Python returns []).
    pub fn resolve(&self, name: Option<&str>) -> Option<usize> {
        match name {
            None => {
                if self.names.is_empty() {
                    None
                } else {
                    Some(0)
                }
            }
            Some(n) => self.names.iter().position(|x| x == n),
        }
    }

    /// The sheet's stored cells, or None for "reads as []" (unknown name). Chartsheets and
    /// every other non-worksheet type are a deliberate refusal (R.chart, RD12); a read
    /// failure is R.range.
    ///
    /// Same cells as calamine's worksheet_range (= worksheet_range_ref with the default
    /// header row: every non-Empty cell of the cells reader, then Range::from_sparse, where
    /// a later cell at the same position wins), but kept sparse: from_sparse allocates the
    /// whole start..end rectangle, which aborted the process (allocation failure) for one
    /// far-away cell (R9 finding). Here nothing is allocated for padding.
    pub fn range(&mut self, name: Option<&str>) -> Result<Option<Sparse>, NotSure> {
        let Some(i) = self.resolve(name) else { return Ok(None) };
        if self.types[i] != SheetType::WorkSheet {
            return Err(NotSure("R.chart"));
        }
        let n = self.names[i].clone();
        let mut reader = self.xlsx.worksheet_cells_reader(&n).map_err(|_| NotSure("R.range"))?;
        let mut cells: Vec<(u32, u32, Data)> = Vec::new();
        loop {
            match reader.next_cell() {
                Ok(Some(cell)) => {
                    if matches!(cell.get_value(), DataRef::Empty) {
                        continue;
                    }
                    let (r, c) = cell.get_position();
                    cells.push((r, c, Data::from(cell.get_value().clone())));
                }
                Ok(None) => break,
                Err(_) => return Err(NotSure("R.range")),
            }
        }
        Ok(Some(Sparse::new(cells)))
    }
}

/// Stored cells of one sheet in row-major order, one per position (the last one written
/// wins, as in Range::from_sparse), and the Python matrix size (end row + 1, end col + 1).
pub struct Sparse {
    pub rows: u64,
    pub cols: u64,
    pub cells: Vec<(u32, u32, Data)>,
}

impl Sparse {
    fn new(mut cells: Vec<(u32, u32, Data)>) -> Sparse {
        if cells.is_empty() {
            return Sparse { rows: 0, cols: 0, cells };
        }
        let rows = cells.iter().map(|c| c.0).max().unwrap() as u64 + 1;
        let cols = cells.iter().map(|c| c.1).max().unwrap() as u64 + 1;
        // stable sort keeps the reading order among equal positions; keep the last one
        cells.sort_by_key(|c| (c.0, c.1));
        let mut out: Vec<(u32, u32, Data)> = Vec::with_capacity(cells.len());
        for c in cells {
            match out.last_mut() {
                Some(l) if l.0 == c.0 && l.1 == c.1 => *l = c,
                _ => out.push(c),
            }
        }
        Sparse { rows, cols, cells: out }
    }
}

// ── cell classes (memo 5.1, 5.3) ────────────────────────────────────────────

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum DClass {
    Time,
    Date,
    DateTime,
    Duration,
}

/// A supported cell: what its Python text depends on.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum Cls<'a> {
    /// Empty, or the empty string: Python text "".
    Empty,
    /// An error cell: its error text (Python: ErrorText, equal to the same plain text).
    Err(&'static str),
    /// A non-empty string.
    Str(&'a str),
    Bool(bool),
    /// A finite float that is not an integral value >= 2^63 in magnitude.
    Num(f64),
    /// A supported date class and its comparison key: time -> ms of the day, date -> day
    /// number, datetime -> ms since the epoch, duration -> total ms.
    Date(DClass, i64),
}

fn time_ms(t: chrono::NaiveTime) -> Result<i64, NotSure> {
    let nanos = t.nanosecond();
    if nanos % 1_000_000 != 0 || nanos >= 1_000_000_000 {
        return Err(NotSure("D.sub_ms"));
    }
    Ok(t.num_seconds_from_midnight() as i64 * 1000 + (nanos / 1_000_000) as i64)
}

/// Date / time / duration classification (memo 5.3 table; H-D).
pub fn classify_date(x: &ExcelDateTime) -> Result<(DClass, i64), NotSure> {
    let s = x.as_f64();
    if !s.is_finite() {
        return Err(NotSure("D.nonfinite"));
    }
    if x.is_duration() {
        if s < 0.0 {
            return Err(NotSure("D.dur_neg"));
        }
        let d = x.as_duration().ok_or(NotSure("D.none"))?;
        let ms = d.num_milliseconds();
        if ms < 0 || ms >= DURATION_DAYS_LIMIT * MS_DAY {
            return Err(NotSure("D.range"));
        }
        return Ok((DClass::Duration, ms));
    }
    if s < 0.0 {
        return Err(NotSure("D.neg"));
    }
    if s >= SERIAL_LIMIT {
        return Err(NotSure("D.range"));
    }
    let dt = x.as_datetime().ok_or(NotSure("D.none"))?;
    let tod = time_ms(dt.time())?;
    if s < 1.0 {
        // time class: the day of a serial below 1 is 1899-12-31 (1900 system, serial + 1)
        // or 1904-01-01 (1904 system); another day means the rounding wrapped (D.wrap).
        let d = dt.date();
        let ok = d == NaiveDate::from_ymd_opt(1899, 12, 31).unwrap()
            || d == NaiveDate::from_ymd_opt(1904, 1, 1).unwrap();
        if !ok {
            return Err(NotSure("D.wrap"));
        }
        Ok((DClass::Time, tod))
    } else if s.fract() == 0.0 {
        if tod != 0 {
            return Err(NotSure("D.int_time"));
        }
        Ok((DClass::Date, dt.date().num_days_from_ce() as i64))
    } else {
        if tod == 0 {
            return Err(NotSure("D.midnight"));
        }
        Ok((DClass::DateTime, dt.and_utc().timestamp_millis()))
    }
}

/// The text of an error cell, as the file stores it.
pub fn error_text(e: &calamine::CellErrorType) -> &'static str {
    use calamine::CellErrorType::*;
    match e {
        Div0 => "#DIV/0!",
        NA => "#N/A",
        Name => "#NAME?",
        Null => "#NULL!",
        Num => "#NUM!",
        Ref => "#REF!",
        Value => "#VALUE!",
        GettingData => "#GETTING_DATA",
    }
}

/// Classifies one stored cell (memo 5.1).
pub fn classify(d: &Data) -> Result<Cls<'_>, NotSure> {
    match d {
        Data::Empty => Ok(Cls::Empty),
        Data::Error(e) => Ok(Cls::Err(error_text(e))),
        Data::String(s) => Ok(if s.is_empty() { Cls::Empty } else { Cls::Str(s.as_str()) }),
        Data::Bool(b) => Ok(Cls::Bool(*b)),
        Data::Float(v) => {
            let v = *v;
            if !v.is_finite() {
                Err(NotSure("F.nonfinite"))
            } else if v.fract() == 0.0 && v.abs() >= TWO_POW_63 {
                Err(NotSure("F.big_int"))
            } else {
                Ok(Cls::Num(v))
            }
        }
        Data::DateTime(x) => classify_date(x).map(|(c, k)| Cls::Date(c, k)),
        Data::DateTimeIso(_) | Data::DurationIso(_) => Err(NotSure("D.iso")),
        Data::Int(_) => Err(NotSure("T.int")),
    }
}

// ── one sheet of one file ───────────────────────────────────────────────────

/// The value-level view of one sheet: the Python matrix size (memo 5.4: anchored at A1,
/// (end row + 1) x (end col + 1); an empty range is []) and every stored (non-Empty) cell
/// in row-major order with its class. Cells outside the stored list read as "".
pub struct SheetCells<'a> {
    pub rows: u64,
    pub cols: u64,
    pub cells: Vec<(u32, u32, Cls<'a>)>,
}

pub fn sheet_cells(r: Option<&Sparse>) -> Result<SheetCells<'_>, NotSure> {
    let Some(r) = r else { return Ok(SheetCells { rows: 0, cols: 0, cells: Vec::new() }) };
    let mut cells = Vec::with_capacity(r.cells.len());
    for (row, col, d) in &r.cells {
        cells.push((*row, *col, classify(d)?));
    }
    Ok(SheetCells { rows: r.rows, cols: r.cols, cells })
}

// ── equality (memo 6.2) ─────────────────────────────────────────────────────

/// Some(true) equal text, Some(false) different text, Err(code) refuse (M.*).
fn cell_eq(a: &Cls<'_>, b: &Cls<'_>) -> Result<bool, NotSure> {
    use Cls::*;
    match (a, b) {
        (Empty, Empty) => Ok(true),
        (Empty, _) | (_, Empty) => Ok(false),
        (Str(x), Str(y)) => Ok(x == y),
        (Err(x), Err(y)) => Ok(x == y),
        (Err(x), Str(y)) | (Str(y), Err(x)) => Ok(x == y),
        // no number, date or bool has an error's text
        (Err(_), _) | (_, Err(_)) => Ok(false),
        (Str(s), Bool(v)) | (Bool(v), Str(s)) => Ok(*s == if *v { "true" } else { "false" }),
        (Str(_), Num(_)) | (Num(_), Str(_)) => Result::Err(NotSure("M.num_text")),
        (Str(_), Date(..)) | (Date(..), Str(_)) => Result::Err(NotSure("M.date_text")),
        (Bool(x), Bool(y)) => Ok(x == y),
        (Bool(_), Num(_)) | (Num(_), Bool(_)) => Ok(false),
        (Bool(_), Date(..)) | (Date(..), Bool(_)) => Ok(false),
        (Num(x), Num(y)) => Ok(x == y),
        (Num(_), Date(..)) | (Date(..), Num(_)) => Result::Err(NotSure("M.num_date")),
        (Date(c1, k1), Date(c2, k2)) => {
            if c1 == c2 {
                Ok(k1 == k2)
            } else {
                Result::Err(NotSure("M.date_class"))
            }
        }
    }
}

/// Python list equality of two value matrices, from their stored cells.
/// A definite difference anywhere wins over a refusal elsewhere (a refusal only means
/// "the text of this pair is not proven"); with no definite difference a refusal stands.
pub fn sheets_equal(a: &SheetCells<'_>, b: &SheetCells<'_>) -> Result<bool, NotSure> {
    if a.rows != b.rows || a.cols != b.cols {
        return Ok(false);
    }
    let (mut i, mut j) = (0usize, 0usize);
    let mut refusal: Option<NotSure> = None;
    let empty = Cls::Empty;
    while i < a.cells.len() || j < b.cells.len() {
        let pa = a.cells.get(i).map(|c| (c.0, c.1));
        let pb = b.cells.get(j).map(|c| (c.0, c.1));
        let (x, y) = match (pa, pb) {
            (Some(p), Some(q)) if p == q => {
                i += 1;
                j += 1;
                (&a.cells[i - 1].2, &b.cells[j - 1].2)
            }
            (Some(p), Some(q)) if p < q => {
                i += 1;
                (&a.cells[i - 1].2, &empty)
            }
            (Some(_), None) => {
                i += 1;
                (&a.cells[i - 1].2, &empty)
            }
            _ => {
                j += 1;
                (&empty, &b.cells[j - 1].2)
            }
        };
        match cell_eq(x, y) {
            Ok(true) => {}
            Ok(false) => return Ok(false),
            Err(e) => {
                if refusal.is_none() {
                    refusal = Some(e);
                }
            }
        }
    }
    match refusal {
        Some(e) => Err(e),
        None => Ok(true),
    }
}

// ── canonical text (memo 5.2 / 5.3), used by the test probe and later by B ──

/// Python repr() of a finite non-integral float, or str(int(v)) of an integral one
/// (memo 5.2). Err(F.*) where the rule refuses.
pub fn float_text(v: f64) -> Result<String, NotSure> {
    if !v.is_finite() {
        return Err(NotSure("F.nonfinite"));
    }
    if v.fract() == 0.0 {
        if v.abs() >= TWO_POW_63 {
            return Err(NotSure("F.big_int"));
        }
        return Ok(format!("{}", v as i64));
    }
    // Shortest digit COUNT from Rust's shortest formatting; the digits themselves from the
    // correctly rounded formatting with that many digits (the nearest decimal of that
    // length, which is what CPython's repr picks). R3 found Rust's shortest digits can
    // differ in the last place for 17-digit values. If the nearest decimal of that length
    // does not read back as v (possible only at a power-of-two boundary), refuse.
    let shortest = format!("{:e}", v);
    let n_digits = shortest
        .split_once('e')
        .map(|(m, _)| m.bytes().filter(|b| b.is_ascii_digit()).count())
        .ok_or(NotSure("F.layout"))?;
    if n_digits == 0 || n_digits > 17 {
        return Err(NotSure("F.layout"));
    }
    let s = format!("{:.*e}", n_digits - 1, v);
    if s.parse::<f64>().map_err(|_| NotSure("F.layout"))? != v {
        return Err(NotSure("F.digits"));
    }
    let (neg, body) = match s.strip_prefix('-') {
        Some(r) => (true, r),
        None => (false, s.as_str()),
    };
    let (mant, exp) = body.split_once('e').ok_or(NotSure("F.layout"))?;
    let e: i32 = exp.parse().map_err(|_| NotSure("F.layout"))?;
    let digits: String = mant.chars().filter(|c| *c != '.').collect();
    if digits.is_empty() || !digits.bytes().all(|b| b.is_ascii_digit()) {
        return Err(NotSure("F.layout"));
    }
    let sign = if neg { "-" } else { "" };
    if e < -4 {
        let mut out = String::from(sign);
        out.push_str(&digits[..1]);
        if digits.len() > 1 {
            out.push('.');
            out.push_str(&digits[1..]);
        }
        out.push_str(&format!("e-{:02}", -e));
        return Ok(out);
    }
    let p = e + 1;
    if p <= 0 {
        return Ok(format!("{}0.{}{}", sign, "0".repeat((-p) as usize), digits));
    }
    let p = p as usize;
    if p < digits.len() {
        return Ok(format!("{}{}.{}", sign, &digits[..p], &digits[p..]));
    }
    Err(NotSure("F.layout"))
}

fn time_text(ms_of_day: i64) -> String {
    let h = ms_of_day / 3_600_000;
    let m = (ms_of_day / 60_000) % 60;
    let s = (ms_of_day / 1000) % 60;
    let us = (ms_of_day % 1000) * 1000;
    if us != 0 {
        format!("{:02}:{:02}:{:02}.{:06}", h, m, s, us)
    } else {
        format!("{:02}:{:02}:{:02}", h, m, s)
    }
}

/// str() of the Python value python-calamine builds for a supported date cell.
pub fn date_text(x: &ExcelDateTime) -> Result<String, NotSure> {
    let (c, k) = classify_date(x)?;
    Ok(match c {
        DClass::Duration => {
            let days = k / MS_DAY;
            let rem = k % MS_DAY;
            let h = rem / 3_600_000;
            let m = (rem / 60_000) % 60;
            let s = (rem / 1000) % 60;
            let us = (rem % 1000) * 1000;
            let mut out = String::new();
            if days != 0 {
                out.push_str(&format!("{} day{}, ", days, if days == 1 { "" } else { "s" }));
            }
            out.push_str(&format!("{}:{:02}:{:02}", h, m, s));
            if us != 0 {
                out.push_str(&format!(".{:06}", us));
            }
            out
        }
        DClass::Time => time_text(k),
        DClass::Date => {
            let d = NaiveDate::from_num_days_from_ce_opt(k as i32).ok_or(NotSure("D.none"))?;
            format!("{:04}-{:02}-{:02}", d.year(), d.month(), d.day())
        }
        DClass::DateTime => {
            let dt = x.as_datetime().ok_or(NotSure("D.none"))?;
            let d = dt.date();
            format!("{:04}-{:02}-{:02} {}", d.year(), d.month(), d.day(), time_text(time_ms(dt.time())?))
        }
    })
}

/// The Python text of one stored cell (B's rule table 5.1).
pub fn cell_text(d: &Data) -> Result<String, NotSure> {
    match d {
        Data::Empty => Ok(String::new()),
        Data::Error(e) => Ok(error_text(e).to_string()),
        Data::String(s) => Ok(s.clone()),
        Data::Bool(b) => Ok(if *b { "true".into() } else { "false".into() }),
        Data::Float(v) => float_text(*v),
        Data::DateTime(x) => date_text(x),
        Data::DateTimeIso(_) | Data::DurationIso(_) => Err(NotSure("D.iso")),
        Data::Int(_) => Err(NotSure("T.int")),
    }
}

// ── loader B (memo 7) ─────────────────────────────────────────────────────────

/// Cap on the padded matrix size of the loader (memo 5.4, decision C10).
pub const LOAD_CELL_CAP: u64 = 50_000_000;

/// The detached part of load_values: the range plus, for every stored cell in used_cells()
/// order, None (take the String payload from the range), Some(text) (a non-string cell's
/// Python text) — empty-text cells are recorded as Some("") and skipped when building.
pub struct Prepared {
    pub rows: u64,
    pub cols: u64,
    pub sparse: Option<Sparse>,
    pub texts: Vec<Option<String>>,
}

pub fn prepare_load(book: &mut Book, name: Option<&str>) -> Result<Prepared, NotSure> {
    let sparse = book.range(name)?;
    let (rows, cols) = sparse.as_ref().map(|s| (s.rows, s.cols)).unwrap_or((0, 0));
    match rows.checked_mul(cols) {
        Some(n) if n <= LOAD_CELL_CAP => {}
        _ => return Err(NotSure("G.too_large")),
    }
    let mut texts = Vec::new();
    if let Some(s) = sparse.as_ref() {
        texts.reserve(s.cells.len());
        for (_r, _c, d) in &s.cells {
            texts.push(match d {
                Data::String(_) => None,
                other => Some(cell_text(other)?),
            });
        }
    }
    Ok(Prepared { rows, cols, sparse, texts })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn float_text_basics() {
        assert_eq!(float_text(1.5).unwrap(), "1.5");
        assert_eq!(float_text(3.0).unwrap(), "3");
        assert_eq!(float_text(-0.0).unwrap(), "0");
        assert_eq!(float_text(1e-5).unwrap(), "1e-05");
        assert_eq!(float_text(0.0001).unwrap(), "0.0001");
        assert_eq!(float_text(0.30000000000000004).unwrap(), "0.30000000000000004");
        assert_eq!(float_text(5e-324).unwrap(), "5e-324");
        assert_eq!(float_text(-1.25e-7).unwrap(), "-1.25e-07");
        assert_eq!(float_text(9007199254740992.0).unwrap(), "9007199254740992");
        assert_eq!(float_text(1e22), Err(NotSure("F.big_int")));
        assert!(float_text(f64::NAN).is_err());
        assert!(float_text(9.3e18).is_err());
    }

    #[test]
    fn eq_table() {
        use Cls::*;
        assert!(cell_eq(&Str("true"), &Bool(true)).unwrap());
        assert!(!cell_eq(&Str("True"), &Bool(true)).unwrap());
        assert!(cell_eq(&Num(0.0), &Num(-0.0)).unwrap());
        assert!(cell_eq(&Str("1"), &Num(1.0)).is_err());
        assert!(!cell_eq(&Empty, &Num(1.0)).unwrap());
        assert!(cell_eq(&Err("#N/A"), &Err("#N/A")).unwrap());
        assert!(cell_eq(&Str("#N/A"), &Err("#N/A")).unwrap());
        assert!(!cell_eq(&Err("#REF!"), &Err("#N/A")).unwrap());
        assert!(!cell_eq(&Err("#N/A"), &Empty).unwrap());
        assert!(!cell_eq(&Num(1.0), &Err("#N/A")).unwrap());
    }
}
