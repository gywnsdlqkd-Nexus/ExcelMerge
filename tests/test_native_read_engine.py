# -*- coding: utf-8 -*-
"""Read port, step R1 (read design memo v2, sections 4.2, 4.3, 17; T8).

- the crate graph and the build identity's calamine_version;
- the runtime pairing of the native engine with the python-calamine binding the loader
  imports (binding SHA-256 + calamine version), classified under the mode contract;
- differential evidence through the path-based loader: the native Xlsx read (test-variant
  probe read_probe) against python-calamine's load_workbook(path) for mislabeled formats,
  formulas with and without cached values, shared and rich strings, a table part, hidden
  sheets, chartsheets and names with entities.
Synthetic workbooks only.
"""
import os
import zipfile

import pytest

from native_read_support import (
    DATE_XFS, XF_PERCENT, XF_TEXT, boolean, dcell, err, fnum, fstr, istr, need_read,
    need_read_test_build, num, py_calamine_cells, py_text, sst, write_book,
)

from excelmerge import loaders, native


@pytest.fixture
def fresh_pairing(monkeypatch):
    """Each test decides the pairing again (it is remembered per process)."""
    monkeypatch.setattr(native, "_READ_PAIRING", None)
    yield
    native._READ_PAIRING = None


# ── crate graph and identity ─────────────────────────────────────────────────

SBOM_PINS = {
    "calamine": "0.35.0", "chrono": "0.4.45", "zip": "7.2.0", "flate2": "1.1.9", "zlib-rs": "0.6.3",
    "zopfli": "0.8.3", "bumpalo": "3.20.3", "crc32fast": "1.5.0", "simd-adler32": "0.3.9",
    "typed-path": "0.12.3", "indexmap": "2.14.0", "hashbrown": "0.17.1", "equivalent": "1.0.2",
    "fast-float2": "0.2.3", "atoi_simd": "0.17.0", "debug_unsafe": "0.1.4", "encoding_rs": "0.8.35",
    "codepage": "0.1.2", "byteorder": "1.5.0", "serde": "1.0.228", "serde_core": "1.0.228",
    "num-traits": "0.2.19", "autocfg": "1.5.1", "log": "0.4.32", "cfg-if": "1.0.4",
}


def _lock_packages():
    path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "native", "Cargo.lock")
    pk, cur = {}, None
    with open(path, encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if line.startswith('name = "'):
                cur = line[8:-1]
            elif line.startswith('version = "') and cur:
                pk.setdefault(cur, []).append(line[11:-1])
                cur = None
    return pk


def test_lock_pins_equal_the_sbom():
    """Memo 4.2 / 17: every crate of the calamine graph is pinned to the python-calamine
    0.7.0 SBOM version. Named deviation: memchr 2.8.4 (ours, SBOM 2.8.2)."""
    pk = _lock_packages()
    for name, ver in SBOM_PINS.items():
        assert pk.get(name) == [ver], (name, pk.get(name))
    assert pk["quick-xml"] == ["0.39.4", "0.42.0"] or sorted(pk["quick-xml"]) == ["0.39.4", "0.42.0"]
    assert pk["memchr"] == ["2.8.4"]
    # no C build step: no cc / bzip2 / zstd / lzma crates
    for bad in ("cc", "bzip2", "bzip2-sys", "zstd", "zstd-sys", "lzma-sys", "xz2"):
        assert bad not in pk


def test_identity_has_calamine_version():
    m = need_read()
    assert m.build_identity()["calamine_version"] == "0.35.0"


# ── runtime pairing (memo 4.3, T8) ───────────────────────────────────────────

def test_venv_binding_is_in_the_pairing_table(fresh_pairing):
    need_read()
    _path, sha = native._binding_sha256()
    assert sha in native.READ_PAIRING
    assert native.READ_PAIRING[sha] == ("python-calamine 0.7.0", "0.35.0")
    ok, reason = native.check_read_pairing(native.discover().identity)
    assert ok, reason


def _book(tmp_path, name="p.xlsx"):
    return write_book(tmp_path / name, [("S", [num(0, 0, "1")])])


def _dispatch_open(mode, p):
    s = native.Scope("read:test", mode_value=mode)
    r = s.dispatch("read_open", lambda mod, paths: mod.read_open(paths), [p])
    return s, r


@pytest.mark.parametrize("mode", ["auto", "required", "strict"])
@pytest.mark.parametrize("case", ["unknown_hash", "import_failure", "version_mismatch"])
def test_pairing_failures_are_incompatible(tmp_path, monkeypatch, fresh_pairing, mode, case):
    need_read()
    p = _book(tmp_path)
    if case == "unknown_hash":
        monkeypatch.setattr(native, "READ_PAIRING", {})
    elif case == "import_failure":
        monkeypatch.setattr(loaders, "_get_calamine", lambda: None)
    else:
        real = native.check_read_pairing
        monkeypatch.setattr(native, "check_read_pairing",
                            lambda ident: real(dict(ident, calamine_version="0.34.0")))
    if mode == "auto":
        s, r = _dispatch_open(mode, p)
        assert r is native.FALLBACK
        c = s.counters()["read_open"]
        assert c["attempts"] == 1 and c["incompatible"] == 1 and c["completions"] == 0
    else:
        with pytest.raises(native.NativeRequiredError):
            _dispatch_open(mode, p)


def test_mode_off_never_checks_the_pairing(tmp_path, monkeypatch, fresh_pairing):
    from excelmerge import folder_compare
    monkeypatch.setenv("EXCELMERGE_NATIVE", "0")      # the oracle's own loads read the mode too
    calls = []
    monkeypatch.setattr(native, "check_read_pairing", lambda ident: calls.append(1) or (False, "x"))
    a = _book(tmp_path, "a.xlsx")
    b = write_book(tmp_path / "b.xlsx", [("S", [num(0, 0, "2")])])
    s = native.Scope("read:test", mode_value="off")
    assert folder_compare.content_equal(a, b, native_scope=s) is False
    assert calls == [] and native._READ_PAIRING is None
    assert s.counters() == {"read_open": {"attempts": 0, "completions": 0, "refused": {}, "unavailable": 0,
                                          "stale": 0, "incompatible": 0, "error": {}, "bypass": {"off": 1}}}


def test_pairing_is_decided_once(tmp_path, monkeypatch, fresh_pairing):
    need_read()
    calls = []
    real = native.check_read_pairing
    monkeypatch.setattr(native, "check_read_pairing", lambda ident: calls.append(1) or real(ident))
    p = _book(tmp_path)
    for _ in range(3):
        _s, h = _dispatch_open("required", p)
        h.close()
    assert calls == [1]


def test_save_ops_ignore_the_read_pairing(tmp_path, monkeypatch, fresh_pairing):
    """A read-pairing failure does not touch the save ports (separate checks)."""
    m = need_read()
    monkeypatch.setattr(native, "READ_PAIRING", {})
    s = native.Scope("save:test", mode_value="required")
    r = s.dispatch("order_scan", "order_scan", b'<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>')
    assert r is None or isinstance(r, str)
    assert s.counters()["order_scan"]["completions"] == 1
    assert m is not None


# ── differential evidence through the path loader (memo 4.3) ─────────────────

def _assert_probe_matches_python(p, sheet, allowed_refusals=()):
    m = need_read_test_build()
    names, rows = py_calamine_cells(p, sheet)
    nnames, _types, nr, nc, cells = m.read_probe(str(p), sheet)
    assert nnames == names
    assert (nr, nc) == ((len(rows), len(rows[0]) if rows else 0))
    got = {(r, c): canon for r, c, _k, _n, _t, _f, _cls, canon in cells}
    for i, row in enumerate(rows):
        assert len(row) == nc
        for j, v in enumerate(row):
            canon = got.get((i, j), "")
            if canon.startswith("!"):
                assert canon[1:] in allowed_refusals, (i, j, v, canon)
                continue
            assert canon == py_text(v), (i, j, repr(v), canon)
    return cells


def test_entry_point_is_open_workbook_auto_by_extension(tmp_path):
    """python-calamine's load_workbook(path) picks the reader from the extension (lower
    case .xlsx -> Xlsx: a ZIP error; anything else -> detection: "Cannot detect file
    format"). The native port reads only .xlsx/.xlsm with the Xlsx reader."""
    m = need_read()
    garbage = b"definitely not a workbook"
    lower = tmp_path / "g.xlsx"
    upper = tmp_path / "g2.XLSX"
    lower.write_bytes(garbage)
    upper.write_bytes(garbage)
    cal = loaders._get_calamine()
    with pytest.raises(Exception) as e1:
        cal.load_workbook(str(lower))
    with pytest.raises(Exception) as e2:
        cal.load_workbook(str(upper))
    assert type(e1.value).__name__ == "ZipError"
    assert "Cannot detect file format" in str(e2.value)
    for p in (lower, upper):
        with pytest.raises(m.NativeUnsupported, match="R.open"):
            m.read_open([str(p)])


@pytest.mark.parametrize("kind", ["garbage", "cfb", "zip_not_ooxml", "empty"])
def test_mislabeled_files_are_refused(tmp_path, kind):
    m = need_read()
    p = tmp_path / "m.xlsx"
    if kind == "garbage":
        p.write_bytes(b"x" * 100)
    elif kind == "cfb":
        p.write_bytes(bytes.fromhex("D0CF11E0A1B11AE1") + b"\0" * 504)
    elif kind == "zip_not_ooxml":
        with zipfile.ZipFile(p, "w") as z:
            z.writestr("a.txt", "x")
    else:
        p.write_bytes(b"")
    with pytest.raises(m.NativeUnsupported, match="R.open"):
        m.read_open([str(p)])
    # the Python oracle cannot read it with python-calamine either
    with pytest.raises(Exception):
        py_calamine_cells(p)


def test_other_extensions_are_refused_natively(tmp_path):
    m = need_read()
    p = write_book(tmp_path / "a.xlsx", [("S", [num(0, 0, "1")])])
    q = tmp_path / "a.xlsb"
    q.write_bytes(open(p, "rb").read())
    with pytest.raises(m.NativeUnsupported, match="R.ext"):
        m.read_open([str(q)])


def _many_cells():
    cells, r = [], 0

    def add(c):
        nonlocal r
        cells.append(c(r))
        r += 1
    for v in ["1.5", "3", "1E-05", "0.30000000000000004", "-0", "abc", " 12 ", "0x10", "+5", "5e-324",
              "2.675", "1.005", "123456789.123", "1E+22"]:
        add(lambda r, v=v: num(r, 0, v))
    for code in ["#DIV/0!", "#N/A", "#NAME?", "#NULL!", "#NUM!", "#REF!", "#VALUE!"]:
        add(lambda r, code=code: err(r, 0, code))
    for b in ("1", "0", "true"):
        add(lambda r, b=b: boolean(r, 0, b))
    add(lambda r: sst(r, 0, 0))
    add(lambda r: sst(r, 0, 1))
    add(lambda r: sst(r, 0, 2))
    add(lambda r: istr(r, 0, "inline 가나 \U0001F600"))
    add(lambda r: fstr(r, 0, "x"))
    add(lambda r: fstr(r, 0, ""))
    add(lambda r: istr(r, 0, "a_x000D_b"))
    add(lambda r: istr(r, 0, "a\r\nb"))
    add(lambda r: fnum(r, 0, "2"))
    add(lambda r: fnum(r, 0, None))
    add(lambda r: (r, 0, '<c r="A%d" t="b"><f>TRUE()</f><v>1</v></c>' % (r + 1)))
    add(lambda r: (r, 0, '<c r="A%d" t="e"><f>1/0</f><v>#DIV/0!</v></c>' % (r + 1)))
    for xf in DATE_XFS.values():
        for v in ["45000", "45000.5", "45000.123456789", "0.5", "0.1234567", "0.25", "0", "1", "59",
                  "60", "61", "1.75", "100.0000001", "0.001", "45000.99999999", "45001", "1.5", "2"]:
            add(lambda r, v=v, xf=xf: num(r, 0, v, s=xf))
    add(lambda r: num(r, 0, "0.125", s=XF_PERCENT))
    add(lambda r: num(r, 0, "12", s=XF_TEXT))
    return cells


@pytest.mark.parametrize("date1904", [False, True])
def test_probe_equals_python_calamine_cell_by_cell(tmp_path, date1904):
    p = write_book(tmp_path / "t.xlsx", [("S", _many_cells())], shared=["plain", ["ri", "ch"], ""],
                   date1904=date1904)
    cells = _assert_probe_matches_python(p, "S", allowed_refusals=("F.big_int",))
    assert len(cells) > 150


def test_table_part_and_hidden_sheets_and_entities(tmp_path):
    table = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<table xmlns="http://schemas.'
             b'openxmlformats.org/spreadsheetml/2006/main" id="1" name="T1" displayName="T1" ref="A1:B2">'
             b'<tableColumns count="2"><tableColumn id="1" name="a"/><tableColumn id="2" name="b"/>'
             b'</tableColumns></table>')
    p = write_book(tmp_path / "t.xlsx",
                   [("A&B", [istr(0, 0, "a"), istr(0, 1, "b"), num(1, 0, "1"), num(1, 1, "2")]),
                    ("Hidden", [num(0, 0, "7")]), ("x<y", [num(2, 2, "3")])],
                   states={"Hidden": "hidden"}, extra={"xl/tables/table1.xml": table})
    for sheet in ("A&B", "Hidden", "x<y", None, "missing"):
        _assert_probe_matches_python(p, sheet)


def test_chartsheet_is_listed_and_refused(tmp_path):
    m = need_read_test_build()
    p = write_book(tmp_path / "c.xlsx", [("Chart1", "chart"), ("Data", [num(0, 0, "1")])])
    names, rows = py_calamine_cells(p, "Chart1")
    assert names == ["Chart1", "Data"] and rows == []
    with pytest.raises(m.NativeUnsupported, match="R.chart"):
        m.read_probe(str(p), "Chart1")
    with pytest.raises(m.NativeUnsupported, match="R.chart"):
        m.read_probe(str(p), None)          # None -> first sheet, which is the chartsheet
    _assert_probe_matches_python(p, "Data")


def test_broken_sheet_is_a_range_failure(tmp_path):
    m = need_read_test_build()
    bad = b'<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="s"><v>99</v></c></row></sheetData></worksheet>'
    p = write_book(tmp_path / "b.xlsx", [("S", bad)], shared=["only"])
    with pytest.raises(Exception):
        py_calamine_cells(p, "S")
    with pytest.raises(m.NativeUnsupported, match="R.range"):
        m.read_probe(str(p), "S")
