//! Python bindings of read port A (read design memo v2, section 6.1).
//!
//! read_open(paths) -> ReadHandle; ReadHandle.sheet_equal(name, ref) -> bool;
//! ReadHandle.close(). A refusal raises _native.NativeUnsupported(code); a panic becomes
//! _native.NativeError through guarded(). Inputs become Rust-owned before detaching; the
//! file work runs detached (GIL released). The handle holds one Mutex per workbook and is
//! used by one thread at a time; no Python state is touched while detached.
use std::path::PathBuf;
use std::sync::Mutex;

use pyo3::prelude::*;
use pyo3::types::{PyList, PyString};

use crate::read_eq::{self, Book, NotSure, SheetCells};
use crate::NativeUnsupported;

#[cfg(feature = "test-hooks")]
mod marker {
    use std::sync::atomic::{AtomicBool, Ordering};

    /// True only while read_open / sheet_equal run inside their detached interval
    /// (memo 8.5 GIL test).
    pub static READ_ACTIVE: AtomicBool = AtomicBool::new(false);

    pub fn set(v: bool) {
        READ_ACTIVE.store(v, Ordering::Release);
    }

    pub fn get() -> bool {
        READ_ACTIVE.load(Ordering::Acquire)
    }
}

#[cfg(not(feature = "test-hooks"))]
mod marker {
    #[inline]
    pub fn set(_v: bool) {}
}

struct MarkerGuard;
impl Drop for MarkerGuard {
    fn drop(&mut self) {
        marker::set(false);
    }
}

fn unsupported(e: NotSure) -> PyErr {
    NativeUnsupported::new_err(e.0)
}

/// One workbook slot: None = absent side (reads as [] for every sheet); Some(None) after
/// close.
type Slot = Option<Mutex<Option<Book>>>;

#[pyclass(frozen, module = "excelmerge._native")]
pub struct ReadHandle {
    books: Vec<Slot>,
}

fn open_all(paths: Vec<Option<PathBuf>>) -> Result<Vec<Slot>, NotSure> {
    let mut out = Vec::with_capacity(paths.len());
    for p in paths {
        match p {
            None => out.push(None),
            Some(p) => out.push(Some(Mutex::new(Some(Book::open(&p)?)))),
        }
    }
    Ok(out)
}

/// Opens every present path with the Xlsx reader (memo 6.1). None = absent side (only
/// the sheet workers pass it). Any open error -> NativeUnsupported("R.open").
#[pyfunction]
fn read_open(py: Python<'_>, paths: Vec<Option<PathBuf>>) -> PyResult<ReadHandle> {
    crate::guarded("read_open", || {
        crate::fault_point("read_open")?;
        if paths.is_empty() {
            return Err(unsupported(NotSure("R.arg")));
        }
        let books = py.detach(|| {
            let _g = MarkerGuard;
            marker::set(true);
            open_all(paths)
        });
        books.map(|books| ReadHandle { books }).map_err(unsupported)
    })
}

impl ReadHandle {
    fn equal_detached(&self, name: Option<&str>, reference: usize) -> Result<bool, NotSure> {
        if reference >= self.books.len() {
            return Err(NotSure("R.arg"));
        }
        // Lock every present book (fixed order); a poisoned or closed slot refuses.
        let mut guards = Vec::with_capacity(self.books.len());
        for slot in &self.books {
            match slot {
                None => guards.push(None),
                Some(m) => {
                    let g = m.lock().map_err(|_| NotSure("R.closed"))?;
                    if g.is_none() {
                        return Err(NotSure("R.closed"));
                    }
                    guards.push(Some(g));
                }
            }
        }
        // Read every range first (input stability check before each file).
        let mut ranges = Vec::with_capacity(guards.len());
        for g in guards.iter_mut() {
            match g {
                None => ranges.push(None),
                Some(g) => {
                    let book = g.as_mut().unwrap();
                    ranges.push(book.range(name)?);
                }
            }
        }
        // Domain pass over every stored cell of every file, then the comparison.
        let mut views: Vec<SheetCells<'_>> = Vec::with_capacity(ranges.len());
        for r in &ranges {
            views.push(read_eq::sheet_cells(r.as_ref())?);
        }
        let mut equal = true;
        let mut refusal: Option<NotSure> = None;
        for (i, v) in views.iter().enumerate() {
            if i == reference {
                continue;
            }
            match read_eq::sheets_equal(&views[reference], v) {
                Ok(true) => {}
                Ok(false) => { equal = false; break; }
                Err(e) => {
                    if refusal.is_none() {
                        refusal = Some(e);
                    }
                }
            }
        }
        for g in guards.iter().flatten() {
            g.as_ref().unwrap().check_unchanged()?;
        }
        if !equal { return Ok(false); }
        match refusal {
            Some(e) => Err(e),
            None => Ok(true),
        }
    }
}

#[pymethods]
impl ReadHandle {
    /// True = every present file's sheet equals file `reference`'s; False = at least one
    /// differs; NativeUnsupported(code) = NOT_SURE (memo 6.2).
    #[pyo3(signature = (name, reference = 0))]
    fn sheet_equal(&self, py: Python<'_>, name: Option<String>, reference: usize) -> PyResult<bool> {
        crate::guarded("sheet_equal", || {
            crate::fault_point("sheet_equal")?;
            let r = py.detach(|| {
                let _g = MarkerGuard;
                marker::set(true);
                self.equal_detached(name.as_deref(), reference)
            });
            r.map_err(unsupported)
        })
    }

    /// Drops the readers. Idempotent; also happens when the handle is dropped.
    fn close(&self, py: Python<'_>) -> PyResult<()> {
        crate::guarded("read_close", || {
            py.detach(|| {
                for m in self.books.iter().flatten() {
                    match m.lock() {
                        Ok(mut g) => {
                            g.take();
                        }
                        Err(p) => {
                            p.into_inner().take();
                        }
                    }
                }
            });
            Ok(())
        })
    }
}

// ── loader B (memo 7) ─────────────────────────────────────────────────────────

/// The value matrix of one sheet as _load_values_calamine returns it (list of rows of
/// str), or NativeUnsupported(code) (memo 7.1). Phase 1 (open, resolve, range, the
/// G.too_large cap, the domain check and the text of every non-string cell) runs detached;
/// phase 2 builds the Python lists on the calling thread (memo 7.2). `error_type` (a str
/// subclass) is called with the text of every error cell; without it they are plain str.
#[pyfunction]
#[pyo3(signature = (path, name = None, error_type = None))]
fn load_values(
    py: Python<'_>,
    path: PathBuf,
    name: Option<String>,
    error_type: Option<Py<PyAny>>,
) -> PyResult<Py<PyList>> {
    use calamine::Data;
    crate::guarded("load_values", || {
        crate::fault_point("load_values")?;
        let (book, prepared) = py
            .detach(|| {
                let _g = MarkerGuard;
                marker::set(true);
                let mut book = Book::open(&path)?;
                let prepared = read_eq::prepare_load(&mut book, name.as_deref())?;
                Ok((book, prepared))
            })
            .map_err(unsupported)?;
        let empty = PyString::new(py, "").into_any().unbind();
        let rows = prepared.rows as usize;
        let cols = prepared.cols as usize;
        let mut grid: Vec<Vec<Py<PyAny>>> = Vec::with_capacity(rows);
        for _ in 0..rows {
            grid.push((0..cols).map(|_| empty.clone_ref(py)).collect());
        }
        if let Some(sp) = prepared.sparse.as_ref() {
            for ((row, col, d), t) in sp.cells.iter().zip(prepared.texts.iter()) {
                let s: &str = match (d, t) {
                    (Data::String(s), None) => s.as_str(),
                    (_, Some(t)) => t.as_str(),
                    _ => continue,
                };
                if s.is_empty() {
                    continue;
                }
                grid[*row as usize][*col as usize] = match (d, error_type.as_ref()) {
                    (Data::Error(_), Some(t)) => t.call1(py, (s,))?,
                    _ => PyString::new(py, s).into_any().unbind(),
                };
            }
        }
        let out = PyList::empty(py);
        for row in grid {
            out.append(PyList::new(py, row)?)?;
        }
        py.detach(|| book.check_unchanged()).map_err(unsupported)?;
        Ok(out.unbind())
    })
}

// ── test variant only ───────────────────────────────────────────────────────

/// Test variant: number of live readers (memo 6.1 handle hygiene).
#[cfg(feature = "test-hooks")]
#[pyfunction]
fn open_reader_count() -> PyResult<usize> {
    crate::guarded("open_reader_count", || {
        Ok(read_eq::OPEN_READERS.load(std::sync::atomic::Ordering::SeqCst))
    })
}

/// Test variant: the read marker (memo 8.5).
#[cfg(feature = "test-hooks")]
#[pyfunction]
fn read_active() -> PyResult<bool> {
    crate::guarded("read_active", || Ok(marker::get()))
}

/// Test variant (R3): Python text of a float under memo 5.2, or NativeUnsupported(code).
#[cfg(feature = "test-hooks")]
#[pyfunction]
fn float_text(v: f64) -> PyResult<String> {
    crate::guarded("float_text", || read_eq::float_text(v).map_err(unsupported))
}

/// Test variant (R1/R4 evidence): the raw calamine view and the canonical text of one
/// sheet. Returns (sheet_names, sheet_types, is_1904, rows, cols, cells) where cells is a
/// list of (row, col, kind, num, text, flag, class_or_code, canon_text_or_code).
///   kind: empty | string | bool | float | int | error | datetime | datetime_iso | duration_iso
///   num: the float / serial value (0.0 otherwise); text: the string payload;
///   flag: bool value, or is_duration for datetime.
/// A refusal of the whole read (open, chart, range) raises NativeUnsupported(code).
#[cfg(feature = "test-hooks")]
#[pyfunction]
#[allow(clippy::type_complexity)]
fn read_probe(
    py: Python<'_>,
    path: PathBuf,
    name: Option<String>,
) -> PyResult<(
    Vec<String>,
    Vec<String>,
    u64,
    u64,
    Vec<(u32, u32, &'static str, f64, String, bool, String, String)>,
)> {
    use calamine::Data;
    crate::guarded("read_probe", || {
        let r = py.detach(|| -> Result<_, NotSure> {
            let mut book = Book::open(&path)?;
            let names = book.sheet_names().to_vec();
            let types = names
                .iter()
                .enumerate()
                .map(|(i, _)| format!("{:?}", book_type(&book, i)))
                .collect::<Vec<_>>();
            let range = book.range(name.as_deref())?;
            let (rows, cols) = range.as_ref().map(|s| (s.rows, s.cols)).unwrap_or((0, 0));
            let mut cells = Vec::new();
            if let Some(rg) = range.as_ref() {
                for (r0, c0, d) in &rg.cells {
                    let (kind, num, text, flag) = match d {
                        Data::Empty => ("empty", 0.0, String::new(), false),
                        Data::String(s) => ("string", 0.0, s.clone(), false),
                        Data::Bool(b) => ("bool", 0.0, String::new(), *b),
                        Data::Float(v) => ("float", *v, String::new(), false),
                        Data::Int(i) => ("int", *i as f64, String::new(), false),
                        Data::Error(e) => ("error", 0.0, format!("{:?}", e), false),
                        Data::DateTime(x) => ("datetime", x.as_f64(), String::new(), x.is_duration()),
                        Data::DateTimeIso(s) => ("datetime_iso", 0.0, s.clone(), false),
                        Data::DurationIso(s) => ("duration_iso", 0.0, s.clone(), false),
                    };
                    let class = match read_eq::classify(d) {
                        Ok(c) => format!("{:?}", c),
                        Err(e) => e.0.to_string(),
                    };
                    let canon = match read_eq::cell_text(d) {
                        Ok(t) => t,
                        Err(e) => format!("!{}", e.0),
                    };
                    cells.push((*r0, *c0, kind, num, text, flag, class, canon));
                }
            }
            Ok((names, types, rows, cols, cells))
        });
        r.map_err(unsupported)
    })
}

#[cfg(feature = "test-hooks")]
fn book_type(b: &Book, i: usize) -> calamine::SheetType {
    b.sheet_type(i)
}

pub fn register(m: &Bound<'_, PyModule>) -> PyResult<()> {
    m.add_class::<ReadHandle>()?;
    m.add_function(wrap_pyfunction!(read_open, m)?)?;
    m.add_function(wrap_pyfunction!(load_values, m)?)?;
    #[cfg(feature = "test-hooks")]
    {
        m.add_function(wrap_pyfunction!(open_reader_count, m)?)?;
        m.add_function(wrap_pyfunction!(read_active, m)?)?;
        m.add_function(wrap_pyfunction!(float_text, m)?)?;
        m.add_function(wrap_pyfunction!(read_probe, m)?)?;
    }
    Ok(())
}
