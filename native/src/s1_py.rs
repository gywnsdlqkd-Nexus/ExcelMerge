//! Python bindings of the S1 ports (registered from lib.rs through register()).
//!
//! Contract (design memo v4, sections 2.3-2.5 and 3): each function returns only a
//! status (None = CLEAN, or a NOT_SURE rule code string) or, for promote_scan, the small
//! promotion lists. Inputs are Rust-owned or borrowed immutable bytes before detaching;
//! the scan runs detached (GIL released) inside the spike's guarded() (a panic becomes
//! _native.NativeError, a RuntimeError) after fault_point() (test variant only). The
//! module API level stays lib.rs API_LEVEL. No global mutable state except the
//! test-only scan marker.
use pyo3::prelude::*;
use pyo3::types::PyBytes;

use crate::s1_ports;
use crate::sheet_g::{self, NotSure};

#[cfg(feature = "test-hooks")]
mod marker {
    use std::sync::atomic::{AtomicBool, Ordering};

    /// True only while a scanner runs inside its detached interval (memo 2.5, step 4).
    pub static SCAN_ACTIVE: AtomicBool = AtomicBool::new(false);

    pub fn set(v: bool) {
        SCAN_ACTIVE.store(v, Ordering::Release);
    }

    pub fn get() -> bool {
        SCAN_ACTIVE.load(Ordering::Acquire)
    }
}

#[cfg(not(feature = "test-hooks"))]
mod marker {
    #[inline]
    pub fn set(_v: bool) {}
}

/// Clears the marker even when the scan panics.
struct MarkerGuard;
impl Drop for MarkerGuard {
    fn drop(&mut self) {
        marker::set(false);
    }
}

/// Runs one scan detached inside the spike's guarded() (panic -> NativeError) after the
/// spike's fault_point() (test variant: panic / error / refuse -> NativeUnsupported).
/// Ok(Ok(v)) = result, Ok(Err(code)) = NOT_SURE.
fn run<T: Send>(py: Python<'_>, op: &'static str, f: impl FnOnce() -> Result<T, NotSure> + Send) -> PyResult<Result<T, &'static str>> {
    crate::guarded(op, || {
        crate::fault_point(op)?;
        let r = py.detach(|| {
            let _g = MarkerGuard;
            marker::set(true);
            f()
        });
        Ok(r.map_err(|NotSure(code)| code))
    })
}

/// Validator alone (step 3): None = inside G, else the NOT_SURE rule code.
#[pyfunction]
fn g_classify(py: Python<'_>, data: &Bound<'_, PyBytes>) -> PyResult<Option<&'static str>> {
    let bytes: &[u8] = data.as_bytes();
    Ok(run(py, "g_classify", || sheet_g::walk(bytes, &mut sheet_g::NoSink))?.err())
}

/// N2: None = CLEAN, else the NOT_SURE rule code.
#[pyfunction]
fn order_scan(py: Python<'_>, data: &Bound<'_, PyBytes>) -> PyResult<Option<&'static str>> {
    let bytes: &[u8] = data.as_bytes();
    Ok(run(py, "order_scan", || s1_ports::order_scan(bytes))?.err())
}

/// N3: None = CLEAN, else the NOT_SURE rule code.
#[pyfunction]
fn formula_scan(py: Python<'_>, data: &Bound<'_, PyBytes>) -> PyResult<Option<&'static str>> {
    let bytes: &[u8] = data.as_bytes();
    Ok(run(py, "formula_scan", || s1_ports::formula_scan(bytes))?.err())
}

/// N1: (None, pop_idx, add_rows, empty_cols) on success, (code, [], [], []) on NOT_SURE.
/// empty_sst (optional): called at most once, only when a row depends on shared strings;
/// returns the indexes whose text is empty. Its exception propagates as is.
#[pyfunction]
#[pyo3(signature = (data, patches, deletes, empty_sst=None))]
#[allow(clippy::type_complexity)]
fn promote_scan(
    py: Python<'_>,
    data: &Bound<'_, PyBytes>,
    patches: Vec<(String, bool)>,
    deletes: Vec<i64>,
    empty_sst: Option<Bound<'_, PyAny>>,
) -> PyResult<(Option<&'static str>, Vec<usize>, Vec<u32>, Vec<String>)> {
    let refuse = |code| Ok((Some(code), Vec::new(), Vec::new(), Vec::new()));
    let bytes: &[u8] = data.as_bytes();
    let first = run(py, "promote", || {
        let sheet = s1_ports::promote_read(bytes, &patches, &deletes)?;
        let out = s1_ports::promote_decide(&sheet, &patches, &deletes, None);
        Ok((sheet, out))
    })?;
    let (sheet, mut out) = match first {
        Ok(x) => x,
        Err(code) => return refuse(code),
    };
    if let (Err(s1_ports::NEEDS_SST), Some(ask)) = (&out, empty_sst) {
        let empty: std::collections::HashSet<u32> = ask.call0()?.extract::<Vec<u32>>()?.into_iter().collect();
        out = crate::guarded("promote", || {
            Ok(py.detach(|| s1_ports::promote_decide(&sheet, &patches, &deletes, Some(&empty))))
        })?;
    }
    match out {
        Ok(o) => Ok((None, o.pop_idx, o.add_rows, o.empty_cols)),
        Err(NotSure(code)) => refuse(code),
    }
}

/// N4: (None, [(request index, s, kind, stored value)]) or (NOT_SURE code, []).
/// Fault hook operation name: "cell_styles" (the dispatch operation).
#[pyfunction]
#[allow(clippy::type_complexity)]
fn cell_facts(
    py: Python<'_>,
    data: &Bound<'_, PyBytes>,
    refs: Vec<String>,
) -> PyResult<(Option<&'static str>, Vec<(usize, Option<String>, Option<&'static str>, Option<String>)>)> {
    let bytes: &[u8] = data.as_bytes();
    match run(py, "cell_styles", || s1_ports::cell_facts(bytes, &refs))? {
        Ok(found) => Ok((None, found.into_iter().map(|f| (f.req, f.style, f.kind, f.raw)).collect())),
        Err(code) => Ok((Some(code), Vec::new())),
    }
}

/// Test-hooks builds only: the scan marker (memo 2.5, repeated at step 4).
#[cfg(feature = "test-hooks")]
#[pyfunction]
fn scan_active() -> PyResult<bool> {
    crate::guarded("scan_active", || Ok(marker::get()))
}

pub fn register(m: &Bound<'_, PyModule>) -> PyResult<()> {
    m.add_function(wrap_pyfunction!(g_classify, m)?)?;
    m.add_function(wrap_pyfunction!(order_scan, m)?)?;
    m.add_function(wrap_pyfunction!(formula_scan, m)?)?;
    m.add_function(wrap_pyfunction!(promote_scan, m)?)?;
    m.add_function(wrap_pyfunction!(cell_facts, m)?)?;
    #[cfg(feature = "test-hooks")]
    m.add_function(wrap_pyfunction!(scan_active, m)?)?;
    Ok(())
}
