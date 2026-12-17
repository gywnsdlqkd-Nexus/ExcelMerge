# -*- coding: utf-8 -*-
"""Read port B (loader), step R9 (read design memo v2, sections 7, 8, 12.2-12.3; AC11, AC18).

The native loader's matrix must equal the isolated Python pipeline's (_load_values_pass)
exactly, or refuse with its code and let Python answer. Synthetic workbooks only.
"""
import math
import os
import random
import threading

import pytest

from native_read_support import (
    DATE_XFS, XF_DATE, XF_HMMSS_DUR, XF_TIME, boolean, clear_caches, err, fstr, gate_problems,
    istr, need_read, need_read_test_build, num, op_counts, oracle_values, styled_empty, write_book,
)

from excelmerge import loaders, native


@pytest.fixture(autouse=True)
def _clean(monkeypatch):
    monkeypatch.delenv("EXCELMERGE_NATIVE_TEST_FAULT", raising=False)
    monkeypatch.delenv("EXCELMERGE_NATIVE_OPS_OFF", raising=False)
    clear_caches()
    yield
    clear_caches()


def _outcome(fn):
    try:
        return ("ok", fn())
    except Exception as e:  # noqa: BLE001
        return ("raise", type(e).__name__)


def native_load(p, sheet, mode="required"):
    clear_caches()
    s = native.Scope("read:test", mode_value=mode)
    r = _outcome(lambda: loaders.load_values_any(str(p), None, sheet, native_scope=s))
    prov = loaders.cached_values(str(p), sheet)
    return r, s.counters(), (prov[1] if prov else None)


def oracle(p, sheet):
    clear_caches()
    return _outcome(lambda: oracle_values(p, sheet))


def check_supported(p, sheet):
    want = oracle(p, sheet)
    got, c, prov = native_load(p, sheet)
    assert got == want, (sheet, got[:1], want[:1])
    assert gate_problems(c, {"load_values": 1}) == [], c
    assert prov == loaders.PROV_NATIVE
    return got


def check_refused(p, sheet, code):
    want = oracle(p, sheet)
    got, c, prov = native_load(p, sheet)
    assert got == want
    assert op_counts(c, "load_values")["refused"] == {code: 1}
    if got[0] == "ok":
        assert prov == loaders.PROV_PY


# ── T2-T4 through the real loader (AC11) ─────────────────────────────────────

def _supported_cells():
    cells, r = [], 0

    def add(c):
        nonlocal r
        cells.append(c(r))
        r += 1
    for v in ["1.5", "3", "1E-05", "0.30000000000000004", "-0", "abc", " 12 ", "0x10", "+5", "5e-324",
              "2.675", "1.005", "123456789.123", "-1788830228487639.2", "9007199254740993"]:
        add(lambda r, v=v: num(r, 0, v))
    for code in ["#DIV/0!", "#N/A", "#NAME?", "#NULL!", "#NUM!", "#REF!", "#VALUE!"]:
        add(lambda r, code=code: err(r, 0, code))
    for b in ("1", "0", "true"):
        add(lambda r, b=b: boolean(r, 0, b))
    add(lambda r: (r, 0, '<c r="A%d" t="s"><v>0</v></c>' % (r + 1)))
    add(lambda r: (r, 0, '<c r="A%d" t="s"><v>1</v></c>' % (r + 1)))
    add(lambda r: istr(r, 0, "가나 \U0001F600"))
    add(lambda r: fstr(r, 0, "x"))
    add(lambda r: fstr(r, 0, ""))
    add(lambda r: istr(r, 0, "a_x000D_b"))
    add(lambda r: istr(r, 0, "a\r\nb"))
    add(lambda r: (r, 0, '<c r="A%d"><f>1+1</f><v>2</v></c>' % (r + 1)))
    add(lambda r: (r, 0, '<c r="A%d"><f>1+1</f></c>' % (r + 1)))
    for xf in DATE_XFS.values():
        for v in ["45000", "45000.5", "45000.123456789", "0.5", "0.1234567", "0.25", "0", "1", "59", "60",
                  "61", "1.75", "100.0000001", "0.001", "45001", "1.5", "2"]:
            add(lambda r, v=v, xf=xf: num(r, 0, v, s=xf))
    add(lambda r: styled_empty(r, 3))
    return cells


@pytest.mark.parametrize("date1904", [False, True])
def test_t2_t3_supported_cells_whole_sheet(tmp_path, date1904):
    need_read()
    p = write_book(tmp_path / "s.xlsx", [("S", _supported_cells())], shared=["plain", ["ri", "ch"]],
                   date1904=date1904)
    got = check_supported(p, "S")
    assert len(got[1]) > 150


@pytest.mark.parametrize("date1904", [False, True])
def test_t3_tie_values_filtered_by_the_probe(tmp_path, date1904):
    m = need_read_test_build()
    rng = random.Random(77 + date1904)
    vals = []
    for _ in range(800):
        d = rng.randrange(1, 2900000)
        base = d + (rng.randrange(0, 86400000) + 0.5) / 86400000.0
        vals += [math.nextafter(base, -math.inf), base, math.nextafter(base, math.inf)]
    for fmt, xf in DATE_XFS.items():
        cells = [num(i // 30, i % 30, repr(v), s=xf) for i, v in enumerate(vals)]
        p = write_book(tmp_path / ("a_%s.xlsx" % fmt), [("S", cells)], date1904=date1904)
        probe = m.read_probe(str(p), "S")[4]
        keep = {(r, c) for r, c, *_x, ct in probe if not ct.startswith("!")}
        cells = [x for x in cells if (x[0], x[1]) in keep]
        q = write_book(tmp_path / ("b_%s.xlsx" % fmt), [("S", cells)], date1904=date1904)
        check_supported(q, "S")


REFUSED = {
    "inf": ([num(0, 0, "INF")], "F.nonfinite"),
    "big_int": ([num(0, 0, "1E+22")], "F.big_int"),
    "midnight": ([num(0, 0, "45000.9999999999", s=XF_DATE)], "D.midnight"),
    "wrap": ([num(0, 0, "0.9999999999", s=XF_TIME)], "D.wrap"),
    "neg": ([num(0, 0, "-1", s=XF_DATE)], "D.neg"),
    "dur_neg": ([num(0, 0, "-0.25", s=XF_HMMSS_DUR)], "D.dur_neg"),
    "range": ([num(0, 0, "2958465", s=XF_DATE)], "D.range"),
    "iso": ([(0, 0, '<c r="A1" t="d"><v>2024-01-02</v></c>')], "D.iso"),
}


@pytest.mark.parametrize("case", list(REFUSED))
def test_refused_sheets_replay(tmp_path, case):
    need_read()
    cells, code = REFUSED[case]
    p = write_book(tmp_path / "r.xlsx", [("S", cells + [num(3, 3, "1")])])
    check_refused(p, "S", code)


def test_t4_geometry_names_and_sheets(tmp_path):
    need_read()
    p = write_book(tmp_path / "g.xlsx", [
        ("P5", [num(2, 2, "3"), styled_empty(4, 4), err(3, 5)]),
        ("Lead", [num(4, 3, "1")]), ("Empty", []), ("StyleOnly", [styled_empty(3, 3)]),
        ("A&B", [num(1, 1, "2")]), ("Hid", [num(0, 0, "1")])], states={"Hid": "hidden"})
    for s in ("P5", "Lead", "A&B", "Hid", None):
        check_supported(p, s)
    for s in ("Empty", "StyleOnly", "missing"):
        got = check_supported(p, s)
        assert got == ("ok", [])


def test_duplicate_and_out_of_order_cells(tmp_path):
    """Same position twice (the later one wins in calamine's from_sparse) and cells out of
    row/column order: the sparse native read must place them like python-calamine."""
    need_read()
    xml = (b'<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
           b'<sheetData><row r="3"><c r="C3"><v>3</v></c><c r="A3"><v>1</v></c></row>'
           b'<row r="1"><c r="B1"><v>7</v></c><c r="B1"><v>8</v></c><c r="A1" t="inlineStr"><is><t>x</t></is></c>'
           b'</row><row r="1"><c r="B1"><v>9</v></c></row></sheetData></worksheet>')
    p = write_book(tmp_path / "dup.xlsx", [("S", xml)])
    check_supported(p, "S")


def test_far_cell_is_cheap_for_port_a(tmp_path):
    """One far cell: port A compares sizes and stored cells only (no padding allocated)."""
    m = need_read()
    a = write_book(tmp_path / "fa.xlsx", [("S", [num(0, 0, "1"), num(1048575, 16383, "2")])])
    b = write_book(tmp_path / "fb.xlsx", [("S", [num(0, 0, "1"), num(1048575, 16383, "2")])])
    h = m.read_open([a, b])
    try:
        assert h.sheet_equal("S", 0) is True
    finally:
        h.close()
    with pytest.raises(m.NativeUnsupported, match="G.too_large"):
        m.load_values(a, "S")


def test_chartsheet_and_broken_sheet(tmp_path):
    need_read()
    p = write_book(tmp_path / "c.xlsx", [("C", "chart"), ("D", [num(0, 0, "1")])])
    check_refused(p, "C", "R.chart")
    check_refused(p, None, "R.chart")
    bad = write_book(tmp_path / "b.xlsx", [("S", b'<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="s"><v>9</v></c></row></sheetData></worksheet>')], shared=["x"])
    check_refused(bad, "S", "R.range")


def test_g_too_large_cap(tmp_path):
    m = need_read()
    p = write_book(tmp_path / "far.xlsx", [("S", [num(0, 0, "1"), num(50001, 999, "2")])])  # 50,002,000 cells
    with pytest.raises(m.NativeUnsupported, match="G.too_large"):
        m.load_values(str(p), "S")
    q = write_book(tmp_path / "near.xlsx", [("S", [num(0, 0, "1"), num(999, 99, "2")])])
    assert len(m.load_values(str(q), "S")) == 1000


def test_t9_loader_inputs(tmp_path):
    m = need_read()
    d = tmp_path / "한글"
    d.mkdir()
    p = write_book(d / "가.xlsx", [("시트", [num(0, 0, "1")])])
    import pathlib
    assert m.load_values(pathlib.Path(p), "시트") == [["1"]]
    s = native.Scope("read:t", mode_value="auto")
    assert s.dispatch("load_values", loaders._native_load, p, 5) is native.FALLBACK
    assert s.counters()["load_values"]["refused"] == {"R.arg": 1}


def test_xls_xlsb_bypass_and_csv_untouched(tmp_path):
    need_read()
    import shutil
    p = write_book(tmp_path / "a.xlsx", [("S", [num(0, 0, "1")])])
    x = str(tmp_path / "a.xlsb")
    shutil.copyfile(p, x)
    s = native.Scope("read:t", mode_value="strict")
    _outcome(lambda: loaders.load_values_any(x, None, "S", native_scope=s))
    assert s.counters()["load_values"]["bypass"] == {"ext": 1}
    c = tmp_path / "a.csv"
    c.write_text("a,b\n1,2\n", encoding="utf-8")
    s2 = native.Scope("read:t", mode_value="strict")
    assert loaders.load_values_any(str(c), native_scope=s2) == [["a", "b"], ["1", "2"]]
    assert s2.counters() == {}


# ── progress callback boundary (7.3, AC18) ───────────────────────────────────

def _callback_run(p, mode, raise_first):
    clear_caches()
    calls = []

    def cb(done, total):
        calls.append((done, total))
        if raise_first and len(calls) == 1:
            raise RuntimeError("callback failed")
    s = native.Scope("read:t", mode_value=mode)
    out = _outcome(lambda: loaders.load_values_any(p, cb, "S", native_scope=s))
    return out, calls, s.counters()


@pytest.mark.parametrize("raise_first", [False, True])
def test_progress_callback_sequence_equal_in_modes(tmp_path, raise_first):
    need_read()
    p = write_book(tmp_path / "cb.xlsx", [("S", [num(r, 0, str(r)) for r in range(1200)])])
    off = _callback_run(p, "off", raise_first)
    on = _callback_run(p, "required", raise_first)
    assert on[0] == off[0] and on[1] == off[1], (on[1], off[1])
    assert op_counts(on[2], "load_values")["completions"] == 1
    if raise_first:
        assert len(off[1]) > 1               # openpyxl called it again per 500 rows and at the end


# ── workers, faults, modes (8.3, 8.4, 12.3) ──────────────────────────────────

def _run(w):
    out = {"done": [], "error": []}
    w.done.connect(lambda *a: out["done"].append(a))
    w.error.connect(out["error"].append)
    w.run()
    return out, native.recent_scopes()[-1]


def _worker(kind, paths):
    if kind == "load":
        from excelmerge.workers import LoadWorker
        return LoadWorker(paths[0], paths[1], "S")
    if kind == "load3":
        from excelmerge.diff3_workers import Load3Worker
        return Load3Worker(paths, "S")
    from excelmerge.workers import PreviewWorker
    return PreviewWorker("a", paths[0], "S")


def _files(tmp_path, n=3):
    return [write_book(tmp_path / ("w%d.xlsx" % i), [("S", [num(0, 0, str(i)), istr(1, 1, "x")])])
            for i in range(n)]


@pytest.mark.parametrize("kind,expected", [("load", 2), ("load3", 3), ("preview", 1)])
def test_workers_count_exactly(tmp_path, monkeypatch, kind, expected):
    need_read()
    paths = _files(tmp_path)
    monkeypatch.setenv("EXCELMERGE_NATIVE", "0")
    want, _s = _run(_worker(kind, paths))
    clear_caches()
    monkeypatch.setenv("EXCELMERGE_NATIVE", "1")
    got, scope = _run(_worker(kind, paths))
    assert got == want and got["error"] == []
    assert scope["label"] == "read:load"
    assert gate_problems(scope["counters"], {"load_values": expected}) == []


@pytest.mark.parametrize("fault", ["load_values:refuse", "load_values:error", "load_values:panic"])
@pytest.mark.parametrize("mode", ["", "1", "strict"])
def test_load_worker_faults(tmp_path, monkeypatch, fault, mode):
    need_read_test_build()
    paths = _files(tmp_path, 2)
    monkeypatch.setenv("EXCELMERGE_NATIVE", "0")
    want, _s = _run(_worker("load", paths))
    clear_caches()
    monkeypatch.setenv("EXCELMERGE_NATIVE", mode)
    monkeypatch.setenv("EXCELMERGE_NATIVE_TEST_FAULT", fault)
    got, scope = _run(_worker("load", paths))
    must_raise = mode == "strict" or (mode == "1" and not fault.endswith("refuse"))
    if must_raise:
        assert len(got["error"]) == 1 and got["done"] == []
    else:
        assert got == want
        c = scope["counters"]["load_values"]
        assert c["attempts"] == 2 and c["completions"] == 0


def test_required_mode_without_load_values(tmp_path, monkeypatch):
    m = need_read()

    class NoLoad:
        def __getattr__(self, name):
            if name == "load_values":
                raise AttributeError(name)
            return getattr(m, name)
    monkeypatch.setattr(native.discover(), "module", NoLoad())
    monkeypatch.setenv("EXCELMERGE_NATIVE", "1")
    got, scope = _run(_worker("load", _files(tmp_path, 2)))
    assert len(got["error"]) == 1
    assert scope["counters"]["load_values"]["incompatible"] >= 1


def test_port_switch_load_values(tmp_path, monkeypatch):
    p = _files(tmp_path, 1)[0]
    for mode, want in (("0", "off"), ("1", "disabled"), ("strict", "disabled")):
        clear_caches()
        monkeypatch.setenv("EXCELMERGE_NATIVE", mode)
        monkeypatch.setenv("EXCELMERGE_NATIVE_OPS_OFF", "load_values")
        s = native.Scope("read:t")
        assert loaders.load_values_any(p, None, "S", native_scope=s) == [["0", ""], ["", "x"]]
        assert s.counters()["load_values"]["bypass"] == {want: 1}


def test_cache_hit_makes_no_dispatch(tmp_path):
    need_read()
    p = _files(tmp_path, 1)[0]
    s = native.Scope("read:t", mode_value="required")
    loaders.load_values_any(p, None, "S", native_scope=s)
    loaders.load_values_any(p, None, "S", native_scope=s)
    assert gate_problems(s.counters(), {"load_values": 1}) == []


# ── random differential, concurrency, GIL ────────────────────────────────────

def test_random_differential(tmp_path):
    need_read()
    rng = random.Random(9)
    makers = [lambda r, c: num(r, c, str(rng.randrange(-9, 99))),
              lambda r, c: num(r, c, repr(rng.randrange(-999, 999) / 16)),
              lambda r, c: istr(r, c, rng.choice(["a", "가", "true", ""])),
              lambda r, c: boolean(r, c, rng.choice("01")), lambda r, c: err(r, c),
              lambda r, c: num(r, c, str(rng.randrange(40000, 46000)), s=XF_DATE),
              lambda r, c: num(r, c, repr(rng.randrange(1, 86400) / 86400), s=XF_TIME),
              lambda r, c: fstr(r, c, rng.choice(["x", ""]))]
    done = 0
    for i in range(500):
        cells = {}
        for _ in range(rng.randrange(0, 12)):
            r, c = rng.randrange(6), rng.randrange(6)
            cells[(r, c)] = rng.choice(makers)(r, c)
        p = write_book(tmp_path / ("r%d.xlsx" % i), [("S", list(cells.values()))])
        check_supported(p, "S")
        done += 1
        os.remove(p)
    assert done == 500


def test_four_threads_equal_serial(tmp_path):
    m = need_read()
    paths = [write_book(tmp_path / ("c%d.xlsx" % i), [("S", [num(r, c, str(r * c + i)) for r in range(300)
                                                             for c in range(5)])]) for i in range(4)]
    serial = [m.load_values(p, "S") for p in paths]
    out = [None] * 4

    def run(i):
        out[i] = m.load_values(paths[i], "S")
    ts = [threading.Thread(target=run, args=(i,)) for i in range(4)]
    for t in ts:
        t.start()
    for t in ts:
        t.join()
    assert out == serial


def test_gil_released_during_load_values(tmp_path):
    m = need_read_test_build()
    p = write_book(tmp_path / "big.xlsx", [("S", [num(r, 0, str(r)) for r in range(200000)])])
    stop, ready, seen = threading.Event(), threading.Event(), [0, 0]

    def beat(probe):
        ready.set()
        while not stop.is_set():
            seen[1] += 1
            seen[0] += probe()
    for probe, work, positive in ((m.read_active, lambda: m.load_values(p, "S"), True),
                                  (m.busy_active, lambda: m.busy_attached(300), False)):
        stop.clear()
        ready.clear()
        seen[:] = [0, 0]
        t = threading.Thread(target=beat, args=(probe,))
        t.start()
        ready.wait()
        work()
        stop.set()
        t.join()
        print("heartbeat", "load_values" if positive else "attached control", seen)
        assert (seen[0] > 0) if positive else (seen[0] == 0)

@pytest.mark.parametrize("mode", ["off", "required"])
def test_copy_after_value_read_preserves_oracle_cache(tmp_path, mode):
    import shutil
    need_read()
    p = write_book(tmp_path / "p.xlsx", [("S", [num(0, 0, 1)])])
    src = write_book(tmp_path / "src.xlsx", [("S", [num(0, 0, 2)])])
    os.utime(src, ns=(os.stat(p).st_atime_ns, os.stat(p).st_mtime_ns))
    scope = native.Scope("read:callback-copy", mode_value=mode)
    def copy_after_read(done, total):
        shutil.copy2(src, p)
    assert loaders.load_values_any(p, copy_after_read, "S", native_scope=scope) == [["1"]]
    assert loaders.load_values_any(p, None, "S", native_scope=scope) == [["1"]]
    clear_caches()
    assert loaders.load_values_any(p, None, "S", native_scope=scope) == [["2"]]

def test_loader_revalidates_open_bytes_before_caching(tmp_path):
    """열린 ZIP의 셀을 해석하는 동안 다른 스레드가 같은 길이·mtime의 ZIP을 덮어쓴다."""
    import shutil
    import time
    import zipfile
    from native_read_support import book_members

    mod = need_read_test_build()
    p, src = tmp_path / "p.xlsx", tmp_path / "src.xlsx"
    cells = [num(i, 0, 1) for i in range(50000)]
    for path, first in ((p, 1), (src, 2)):
        cells[0] = num(0, 0, first)
        with zipfile.ZipFile(path, "w", zipfile.ZIP_STORED) as book:
            for k, v in book_members([("S", cells)]).items():
                book.writestr(k, v)
    os.utime(src, ns=(p.stat().st_atime_ns, p.stat().st_mtime_ns))
    assert src.stat().st_size == p.stat().st_size
    base = mod.open_reader_count()
    copied = threading.Event()

    def update():
        deadline = time.monotonic() + 5
        while time.monotonic() < deadline:
            if mod.open_reader_count() > base:
                shutil.copy2(src, p)
                copied.set()
                return
            time.sleep(0.0005)

    worker = threading.Thread(target=update)
    scope = native.Scope("read:loader-copy", mode_value="required")
    worker.start()
    try:
        result = loaders.load_values_any(str(p), None, "S", native_scope=scope)
    finally:
        worker.join()
    assert copied.is_set()
    assert scope.counters()["load_values"]["refused"] == {"R.changed": 1}
    assert result[0] == ["2"]
    assert loaders.cached_values(str(p), "S") == (result, loaders.PROV_PY)
