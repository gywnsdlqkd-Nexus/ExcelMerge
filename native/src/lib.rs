//! ExcelMerge native module (phase 1 spike, design memo v4 sections 1 and 2).
//!
//! Python imports this module only through the shim `excelmerge/native.py`, which
//! validates the build identity once per process and falls back to Python (or raises
//! NativeRequiredError in modes 1/strict) on any refusal, failure or bad identity.
//!
//! Every exported function body runs inside `guarded()` (catch_unwind): a Rust panic
//! becomes `_native.NativeError` (a RuntimeError), never pyo3's BaseException-derived
//! PanicException. Test-only functions and the fault hook exist only in the `test`
//! variant (cargo feature `test-hooks`); the release guard rejects that variant.
use std::any::Any;
use std::panic::{catch_unwind, AssertUnwindSafe};
use std::sync::atomic::{AtomicBool, Ordering};
use std::time::{Duration, Instant};

use pyo3::create_exception;
use pyo3::exceptions::{PyException, PyRuntimeError};
use pyo3::prelude::*;
use pyo3::types::{PyBytes, PyDict};

// S1 save-path fast paths (design memo v4 section 3): grammar G validator, the N1/N2/N3
// ports and their Python bindings.
mod s1_ports;
mod s1_py;
mod sheet_g;
// Read/equality port A (read design memo v2, sections 4-6).
mod read_eq;
mod read_py;

// Input outside the proven subset (NOT_SURE); the caller runs the Python oracle.
create_exception!(_native, NativeUnsupported, PyException);
// Native failure, including a contained panic. Subclass of RuntimeError (an Exception).
create_exception!(_native, NativeError, PyRuntimeError);

/// API level of this module's Python-facing contract; the shim refuses unknown levels.
pub const API_LEVEL: u32 = 1;

const IDENTITY: &str = env!("EXCELMERGE_NATIVE_IDENTITY");
const VERSION: &str = env!("EXCELMERGE_NATIVE_VERSION");

// True only while busy() spins inside its detached (GIL-released) interval.
static BUSY_ACTIVE: AtomicBool = AtomicBool::new(false);

fn panic_text(p: &(dyn Any + Send)) -> String {
    if let Some(s) = p.downcast_ref::<&str>() {
        (*s).to_string()
    } else if let Some(s) = p.downcast_ref::<String>() {
        s.clone()
    } else {
        "non-string panic payload".to_string()
    }
}

/// Runs an exported function body; a panic becomes NativeError.
pub fn guarded<T>(op: &str, f: impl FnOnce() -> PyResult<T>) -> PyResult<T> {
    match catch_unwind(AssertUnwindSafe(f)) {
        Ok(r) => r,
        Err(p) => Err(NativeError::new_err(format!("native {}: panic: {}", op, panic_text(&*p)))),
    }
}

#[cfg(feature = "test-hooks")]
mod hooks {
    /// EXCELMERGE_NATIVE_TEST_FAULT=<operation>:panic|error|refuse (memo 2.4), read per call.
    pub fn fault(op: &str) -> Option<String> {
        let v = std::env::var("EXCELMERGE_NATIVE_TEST_FAULT").ok()?;
        let (o, k) = v.split_once(':')?;
        if o == op {
            Some(k.to_string())
        } else {
            None
        }
    }
}

#[cfg(not(feature = "test-hooks"))]
mod hooks {
    #[inline]
    pub fn fault(_op: &str) -> Option<String> {
        None
    }
}

/// Test variant only: applies an injected fault for `op`. Call inside guarded().
pub fn fault_point(op: &str) -> PyResult<()> {
    match hooks::fault(op).as_deref() {
        Some("panic") => panic!("injected native panic ({})", op),
        Some("error") => Err(NativeError::new_err(format!("injected native error ({})", op))),
        Some("refuse") => Err(NativeUnsupported::new_err("TEST.refuse")),
        _ => Ok(()),
    }
}

/// Readable build identity (diagnostics): "<crate>+<source hash>;variant=...;...".
#[pyfunction]
fn version() -> PyResult<&'static str> {
    guarded("version", || Ok(VERSION))
}

/// Structured build identity (memo 1.2): every build input plus api_level.
#[pyfunction]
fn build_identity(py: Python<'_>) -> PyResult<Bound<'_, PyDict>> {
    guarded("build_identity", || {
        let d = PyDict::new(py);
        d.set_item("api_level", API_LEVEL)?;
        for pair in IDENTITY.split(';') {
            if let Some((k, v)) = pair.split_once('=') {
                d.set_item(k, v)?;
            }
        }
        Ok(d)
    })
}

/// Counts occurrences of the three bytes `<c `.
fn count_c_tags(data: &[u8]) -> usize {
    let mut n = 0usize;
    let mut i = 0usize;
    let len = data.len();
    while i + 2 < len {
        if data[i] == b'<' && data[i + 1] == b'c' && data[i + 2] == b' ' {
            n += 1;
            i += 3;
        } else {
            i += 1;
        }
    }
    n
}

/// Counts `<c ` in `data` with the GIL released. The bytes are borrowed, not copied.
/// Fault hook operation name: "scan_len".
#[pyfunction]
fn scan_len(py: Python<'_>, data: &Bound<'_, PyBytes>) -> PyResult<usize> {
    guarded("scan_len", || {
        fault_point("scan_len")?;
        let bytes: &[u8] = data.as_bytes();
        Ok(py.detach(|| count_c_tags(bytes)))
    })
}

fn spin(ms: u64) {
    let end = Instant::now() + Duration::from_millis(ms);
    while Instant::now() < end {
        std::hint::spin_loop();
    }
}

/// Spins for `ms` milliseconds with the GIL released (P4). The marker is true exactly
/// while the detached spin runs.
#[pyfunction]
fn busy(py: Python<'_>, ms: u64) -> PyResult<()> {
    guarded("busy", || {
        py.detach(|| {
            BUSY_ACTIVE.store(true, Ordering::Release);
            spin(ms);
            BUSY_ACTIVE.store(false, Ordering::Release);
        });
        Ok(())
    })
}

/// Whether busy() (or busy_attached()) is inside its spin right now (P4 marker getter).
#[pyfunction]
fn busy_active() -> PyResult<bool> {
    guarded("busy_active", || Ok(BUSY_ACTIVE.load(Ordering::Acquire)))
}

/// Test variant: the same spin and marker with the GIL held (P4 negative control).
#[cfg(feature = "test-hooks")]
#[pyfunction]
fn busy_attached(ms: u64) -> PyResult<()> {
    guarded("busy_attached", || {
        BUSY_ACTIVE.store(true, Ordering::Release);
        spin(ms);
        BUSY_ACTIVE.store(false, Ordering::Release);
        Ok(())
    })
}

/// Test variant: panics on purpose; reaches Python as NativeError (P6).
#[cfg(feature = "test-hooks")]
#[pyfunction]
fn panic_for_test() -> PyResult<()> {
    guarded("panic_for_test", || -> PyResult<()> { panic!("excelmerge native panic_for_test") })
}

/// Test variant (P5): like scan_len, plus the nanoseconds of the scan itself.
#[cfg(feature = "test-hooks")]
#[pyfunction]
fn scan_ns(py: Python<'_>, data: &Bound<'_, PyBytes>) -> PyResult<(usize, u64)> {
    guarded("scan_ns", || {
        let bytes: &[u8] = data.as_bytes();
        Ok(py.detach(|| {
            let t0 = Instant::now();
            let n = count_c_tags(bytes);
            (n, t0.elapsed().as_nanos() as u64)
        }))
    })
}

#[pymodule]
fn _native(m: &Bound<'_, PyModule>) -> PyResult<()> {
    // V2-04: module initialization also runs inside the panic boundary.
    guarded("module_init", || {
        m.add("NativeUnsupported", m.py().get_type::<NativeUnsupported>())?;
        m.add("NativeError", m.py().get_type::<NativeError>())?;
        m.add("API_LEVEL", API_LEVEL)?;
        m.add_function(wrap_pyfunction!(version, m)?)?;
        m.add_function(wrap_pyfunction!(build_identity, m)?)?;
        m.add_function(wrap_pyfunction!(scan_len, m)?)?;
        m.add_function(wrap_pyfunction!(busy, m)?)?;
        m.add_function(wrap_pyfunction!(busy_active, m)?)?;
        s1_py::register(m)?;
        read_py::register(m)?;
        #[cfg(feature = "test-hooks")]
        {
            m.add_function(wrap_pyfunction!(busy_attached, m)?)?;
            m.add_function(wrap_pyfunction!(panic_for_test, m)?)?;
            m.add_function(wrap_pyfunction!(scan_ns, m)?)?;
        }
        Ok(())
    })
}
