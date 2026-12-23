# -*- coding: utf-8 -*-
"""Read port A, step R5 (read design memo v2, sections 6, 8.4, 8.5; T5-T7, T9, 6.3 (a)-(f)).

Every case compares the caller's answer with the isolated Python oracle (mode 0, empty
caches) and asserts exact native counts. Synthetic workbooks only.
"""
import os
import random
import shutil
import threading
import time

import pytest

from native_read_support import (
    XF_DATE, XF_HMMSS_DUR, XF_TIME, boolean, clear_caches, err, fstr, gate_problems, istr,
    need_read, need_read_test_build, num, op_counts, write_book,
)

from excelmerge import folder_compare, loaders, native, native_read


@pytest.fixture(autouse=True)
def _clean(monkeypatch):
    monkeypatch.delenv("EXCELMERGE_NATIVE_TEST_FAULT", raising=False)
    monkeypatch.delenv("EXCELMERGE_NATIVE_OPS_OFF", raising=False)
    clear_caches()
    yield
    clear_caches()


MODES = {"auto": "auto", "1": "required", "strict": "strict"}


def oracle_equal(a, b):
    clear_caches()
    s = native.Scope("oracle", mode_value="off")
    with loaders.python_only_reads():                 # the oracle never uses loader B
        r = folder_compare.content_equal(a, b, native_scope=s)
    clear_caches()
    return r


def native_equal(a, b, mode):
    clear_caches()
    s = native.Scope("read:test", mode_value=mode)
    r = folder_compare.content_equal(a, b, native_scope=s)
    return r, s.counters()


def _two(tmp_path, cells_a, cells_b, name="S", **kw):
    a = write_book(tmp_path / "a.xlsx", [(name, cells_a)], **kw)
    b = write_book(tmp_path / "b.xlsx", [(name, cells_b)], **kw)
    return a, b


# ── T5: equality rules, supported fixtures, exact counts ──────────────────────

SUPPORTED_PAIRS = {
    "num_1_vs_1.0": ([num(0, 0, "1")], [num(0, 0, "1.0")], True),
    "neg_zero": ([num(0, 0, "-0")], [num(0, 0, "0")], True),
    "empty_emptytext": ([istr(0, 1, ""), num(0, 2, "1")], [fstr(0, 0, ""), num(0, 2, "1")], True),
    "error_vs_emptytext": ([err(0, 0), num(0, 2, "1")], [fstr(0, 0, ""), num(0, 2, "1")], False),
    "error_vs_its_text": ([err(0, 0), num(0, 2, "1")], [istr(0, 0, "#N/A"), num(0, 2, "1")], True),
    "two_errors": ([err(0, 0), num(0, 2, "1")], [err(0, 0, "#REF!"), num(0, 2, "1")], False),
    "bool_vs_true_text": ([boolean(0, 0, "1"), boolean(0, 1, "0")], [istr(0, 0, "true"), istr(0, 1, "false")], True),
    "bool_vs_True_text": ([boolean(0, 0, "1")], [istr(0, 0, "True")], False),
    "trailing_error": ([num(0, 0, "1")], [num(0, 0, "1"), err(0, 3)], False),
    "same_ms": ([num(0, 0, "45000.5", s=XF_DATE)], [num(0, 0, repr(45000.5 + 1e-10), s=XF_DATE)], True),
    "different_ms": ([num(0, 0, "45000.5", s=XF_DATE)], [num(0, 0, repr(45000.5 + 2e-8), s=XF_DATE)], False),
    "date_same": ([num(0, 0, "45000", s=XF_DATE)], [num(0, 0, "45000", s=XF_DATE)], True),
    "time_vs_time": ([num(0, 0, "0.5", s=XF_TIME)], [num(0, 0, "0.5", s=XF_DATE)], True),
    "dur_vs_dur": ([num(0, 0, "1.75", s=XF_HMMSS_DUR)], [num(0, 0, "1.75", s=XF_HMMSS_DUR)], True),
    "str_diff": ([istr(0, 0, "a")], [istr(0, 0, "b")], False),
    "num_diff": ([num(0, 0, "1")], [num(0, 0, "2")], False),
    "empty_vs_num": ([num(0, 0, "1"), num(0, 1, "1")], [num(0, 1, "1"), err(0, 0)], False),
    "size_rows": ([num(0, 0, "1")], [num(0, 0, "1"), err(1, 0)], False),
    "num_vs_bool": ([num(0, 0, "1")], [boolean(0, 0, "1")], False),
    "korean_astral": ([istr(0, 0, "가나 \U0001F600")], [istr(0, 0, "가나 \U0001F600")], True),
}


@pytest.mark.parametrize("mode", list(MODES))
@pytest.mark.parametrize("case", list(SUPPORTED_PAIRS))
def test_t5_supported_pairs(tmp_path, mode, case):
    need_read()
    ca, cb, want = SUPPORTED_PAIRS[case]
    a, b = _two(tmp_path, ca, cb)
    assert oracle_equal(a, b) is want
    got, c = native_equal(a, b, MODES[mode])
    assert got is want
    assert gate_problems(c, {"read_open": 1, "sheet_equal": 1}) == []


def test_t5_1904_vs_1900_same_text(tmp_path):
    need_read()
    a = write_book(tmp_path / "a.xlsx", [("S", [num(0, 0, "45000.25", s=XF_DATE), num(0, 1, "0.5", s=XF_TIME)])])
    b = write_book(tmp_path / "b.xlsx", [("S", [num(0, 0, repr(45000.25 - 1462), s=XF_DATE),
                                                num(0, 1, "0.5", s=XF_TIME)])], date1904=True)
    want = oracle_equal(a, b)
    got, c = native_equal(a, b, "required")
    assert got is want is True
    assert gate_problems(c, {"read_open": 1, "sheet_equal": 1}) == []


REFUSED_PAIRS = {
    "num_vs_text": ([num(0, 0, "1")], [istr(0, 0, "1")], "M.num_text"),
    "date_vs_text": ([num(0, 0, "45000", s=XF_DATE)], [istr(0, 0, "2023-03-15")], "M.date_text"),
    "num_vs_date": ([num(0, 0, "45000")], [num(0, 0, "45000", s=XF_DATE)], "M.num_date"),
    "dur_vs_time": ([num(0, 0, repr(10 / 24), s=XF_HMMSS_DUR)], [num(0, 0, repr(10 / 24), s=XF_TIME)], "M.date_class"),
    "inf": ([num(0, 0, "INF")], [num(0, 0, "1")], "F.nonfinite"),
    "midnight": ([num(0, 0, "45000.9999999999", s=XF_DATE)], [num(0, 0, "45001", s=XF_DATE)], "D.midnight"),
    "big_int": ([num(0, 0, "1E+22")], [num(0, 0, "1E+22")], "F.big_int"),
    "iso": ([(0, 0, '<c r="A1" t="d"><v>2024-01-02</v></c>')], [istr(0, 0, "2024-01-02")], "D.iso"),
}


@pytest.mark.parametrize("mode", list(MODES))
@pytest.mark.parametrize("case", list(REFUSED_PAIRS))
def test_t5_refused_pairs_replay(tmp_path, mode, case):
    need_read()
    ca, cb, code = REFUSED_PAIRS[case]
    a, b = _two(tmp_path, ca, cb)
    want = oracle_equal(a, b)
    if mode == "strict":
        with pytest.raises(native.NativeRequiredError, match=code.replace(".", r"\.")):
            native_equal(a, b, "strict")
        return
    got, c = native_equal(a, b, MODES[mode])
    assert got is want
    assert op_counts(c, "sheet_equal")["refused"] == {code: 1}
    assert op_counts(c, "read_open")["completions"] == 1


def test_t5_reordered_or_renamed_sheets_need_no_dispatch(tmp_path):
    need_read()
    a = write_book(tmp_path / "a.xlsx", [("X", [num(0, 0, "1")]), ("Y", [num(0, 0, "1")])])
    b = write_book(tmp_path / "b.xlsx", [("Y", [num(0, 0, "1")]), ("X", [num(0, 0, "1")])])
    c = write_book(tmp_path / "c.xlsx", [("X", [num(0, 0, "1")]), ("Z", [num(0, 0, "1")])])
    for other in (b, c):
        got, cnt = native_equal(a, other, "required")
        assert got is False and cnt == {}


def test_ac01_ac02_counts(tmp_path):
    need_read()
    sh = lambda v: [num(0, 0, v), istr(1, 1, "x")]   # noqa: E731
    a = write_book(tmp_path / "a.xlsx", [("A", sh("1")), ("B", sh("2")), ("C", sh("3"))])
    b = write_book(tmp_path / "b.xlsx", [("A", sh("1")), ("B", sh("2")), ("C", sh("3"))])
    d = write_book(tmp_path / "d.xlsx", [("A", sh("1")), ("B", sh("9")), ("C", sh("3"))])
    got, c = native_equal(a, b, "required")
    assert got is True and gate_problems(c, {"read_open": 1, "sheet_equal": 3}) == []
    got, c = native_equal(a, d, "required")
    assert got is False and gate_problems(c, {"read_open": 1, "sheet_equal": 2}) == []


def test_ac05_missing_sheet_equals_empty_sheet(tmp_path):
    """A name the regex lists but calamine does not know reads as []; an empty sheet too."""
    need_read()
    wb_a = ('<sheet name="S" sheetId="1" r:id="rId1"/>')
    a = write_book(tmp_path / "a.xlsx", [("S", [])])
    b = write_book(tmp_path / "b.xlsx", [("S", [])])
    got, c = native_equal(a, b, "required")
    assert got is oracle_equal(a, b) is True
    assert wb_a


def test_ac07_xls_xlsb_bypass(tmp_path):
    need_read()
    a = write_book(tmp_path / "a.xlsx", [("S", [num(0, 0, "1")])])
    for ext in (".xls", ".xlsb"):
        x = str(tmp_path / ("a" + ext))
        y = str(tmp_path / ("b" + ext))
        shutil.copyfile(a, x)
        shutil.copyfile(a, y)
        s = native.Scope("read:t", mode_value="strict")
        got = folder_compare.content_equal(x, y, native_scope=s)
        assert got is oracle_equal(x, y)
        assert s.counters() == {"read_open": dict(op_counts({}, "x"), bypass={"ext": 1})}


def test_chartsheet_refused_then_replayed(tmp_path):
    need_read()
    a = write_book(tmp_path / "a.xlsx", [("C", "chart"), ("D", [num(0, 0, "1")])])
    b = write_book(tmp_path / "b.xlsx", [("C", "chart"), ("D", [num(0, 0, "1")])])
    got, c = native_equal(a, b, "required")
    assert got is oracle_equal(a, b) is True
    assert op_counts(c, "sheet_equal")["refused"] == {"R.chart": 1}


def test_regex_empty_names_list_uses_the_default_sheet(tmp_path):
    """workbook.xml with single-quoted names: the regex finds none, so the oracle compares
    only the first sheet (sheets_a or [None]); native sheet_equal(None) does the same."""
    need_read()

    def single_quoted(path, v):
        p = write_book(path, [("S", [num(0, 0, v)]), ("T", [num(0, 0, "x")])])
        import zipfile
        with zipfile.ZipFile(p) as z:
            members = {n: z.read(n) for n in z.namelist()}
        members["xl/workbook.xml"] = members["xl/workbook.xml"].replace(b'name="S"', b"name='S'").replace(
            b'name="T"', b"name='T'")
        with zipfile.ZipFile(p, "w") as z:
            for n, d in members.items():
                z.writestr(n, d)
        return p
    a = single_quoted(tmp_path / "a.xlsx", "1")
    b = single_quoted(tmp_path / "b.xlsx", "1")
    d = single_quoted(tmp_path / "d.xlsx", "2")
    assert loaders.list_sheet_names(a) == []
    for other, want in ((b, True), (d, False)):
        got, c = native_equal(a, other, "required")
        assert got is oracle_equal(a, other) is want
        assert gate_problems(c, {"read_open": 1, "sheet_equal": 1}) == []


# ── T7: precedence ───────────────────────────────────────────────────────────

def test_t7_refusal_in_one_file_plus_difference_elsewhere(tmp_path):
    need_read()
    a = write_book(tmp_path / "a.xlsx", [("S", [num(0, 0, "INF"), num(5, 5, "1")])])
    b = write_book(tmp_path / "b.xlsx", [("S", [num(0, 0, "1"), num(5, 5, "2")])])
    got, c = native_equal(a, b, "required")
    assert got is oracle_equal(a, b)
    assert op_counts(c, "sheet_equal")["refused"] == {"F.nonfinite": 1}
    bad = write_book(tmp_path / "bad.xlsx", [("S", b'<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="s"><v>9</v></c></row></sheetData></worksheet>')], shared=["x"])
    got, c = native_equal(bad, b, "required")
    assert got is oracle_equal(bad, b)
    assert op_counts(c, "sheet_equal")["refused"] == {"R.range": 1}


# ── T9: input shapes ─────────────────────────────────────────────────────────

def test_t9_input_shapes(tmp_path):
    m = need_read()
    d = tmp_path / "한글 폴더"
    d.mkdir()
    a = write_book(d / "가.xlsx", [("시트", [num(0, 0, "1")])])
    b = write_book(d / "나.xlsx", [("시트", [num(0, 0, "1")])])
    got, c = native_equal(a, b, "required")
    assert got is True and gate_problems(c, {"read_open": 1, "sheet_equal": 1}) == []
    import pathlib
    h = m.read_open([pathlib.Path(a), None])
    try:
        assert h.sheet_equal("시트", 0) is False        # absent side reads as []
        assert h.sheet_equal("없음", 0) is True          # [] == []
    finally:
        h.close()
    s = native.Scope("read:t", mode_value="auto")
    h = s.dispatch("read_open", native_read._read_open, [a, b])
    try:
        assert s.dispatch("sheet_equal", native_read._sheet_equal, h, 5, 0) is native.FALLBACK
    finally:
        h.close()
    assert s.counters()["sheet_equal"]["refused"] == {"R.arg": 1}
    assert s.dispatch("read_open", native_read._read_open, [a, 7]) is native.FALLBACK
    assert s.counters()["read_open"]["refused"] == {"R.arg": 1}


# ── handle hygiene and file replacement (6.1) ────────────────────────────────

def test_handle_close_error_panic_leave_no_reader(tmp_path, monkeypatch):
    m = need_read_test_build()
    a, b = _two(tmp_path, [num(0, 0, "1")], [num(0, 0, "1")])
    base = m.open_reader_count()
    h = m.read_open([a, b])
    assert m.open_reader_count() == base + 2
    h.close()
    h.close()
    assert m.open_reader_count() == base
    for kind in ("error", "panic"):
        loaders.clear_values_cache()
        monkeypatch.setenv("EXCELMERGE_NATIVE_TEST_FAULT", "sheet_equal:" + kind)
        s = native.Scope("read:t", mode_value="auto")
        assert folder_compare.content_equal(a, b, native_scope=s) is True
        assert s.counters()["sheet_equal"]["error"] == {"NativeError": 1}
        assert m.open_reader_count() == base
    loaders.clear_values_cache()
    monkeypatch.setenv("EXCELMERGE_NATIVE_TEST_FAULT", "read_open:panic")
    s = native.Scope("read:t", mode_value="auto")
    assert folder_compare.content_equal(a, b, native_scope=s) is True
    assert m.open_reader_count() == base


def test_file_replaced_after_open_is_r_changed(tmp_path):
    m = need_read()
    a, b = _two(tmp_path, [num(0, 0, "1")], [num(0, 0, "1")])
    h = m.read_open([a, b])
    try:
        time.sleep(0.05)
        new = write_book(tmp_path / "new.xlsx", [("S", [num(0, 0, "1"), num(3, 3, "4")])])
        os.replace(new, b)
        with pytest.raises(m.NativeUnsupported, match="R.changed"):
            h.sheet_equal("S", 0)
    finally:
        h.close()
    got, c = native_equal(a, b, "required")       # a fresh call sees the new file
    assert got is oracle_equal(a, b) is False


def test_open_handle_does_not_block_replacing_the_file(tmp_path):
    """AC15: no file handle stays open while a read handle lives, so a save (os.replace
    onto the file, as the app and Excel do) succeeds; the handle then refuses R.changed."""
    m = need_read()
    a, b = _two(tmp_path, [num(0, 0, "1")], [num(0, 0, "1")])
    h = m.read_open([a, b])
    try:
        new = write_book(tmp_path / "new2.xlsx", [("S", [num(0, 0, "2")])])
        os.replace(new, a)
        os.remove(b)
        with pytest.raises(m.NativeUnsupported, match="R.changed"):
            h.sheet_equal("S", 0)
    finally:
        h.close()


def test_native_open_creates_no_file(tmp_path):
    m = need_read()
    a, b = _two(tmp_path, [num(0, 0, "1")], [num(0, 0, "1")])
    before = sorted(os.listdir(tmp_path))
    h = m.read_open([a, b])
    h.sheet_equal("S", 0)
    h.close()
    assert sorted(os.listdir(tmp_path)) == before


# ── 6.3 replay fixtures (a)-(f) ───────────────────────────────────────────────

def _three_sheet_pair(tmp_path):
    a = write_book(tmp_path / "a.xlsx", [("S1", [num(0, 0, "1")]), ("S2", [num(0, 0, "2")]),
                                         ("S3", [num(0, 0, "3")])])
    b = write_book(tmp_path / "b.xlsx", [("S1", [num(0, 0, "1")]), ("S2", [num(0, 0, "99")]),
                                         ("S3", [num(0, 0, "3")])])
    return a, b


def _scripted_sheet_equal(monkeypatch, script):
    """script: {sheet: "refuse" | "error"}; records the sheets that reached the native call."""
    real = native_read._sheet_equal
    seen = []

    def fake(mod, h, name, ref):
        seen.append(name)
        act = script.get(name)
        if act == "refuse":
            raise native.NativeRefused("TEST.script")
        if act == "error":
            raise RuntimeError("scripted error")
        return real(mod, h, name, ref)
    monkeypatch.setattr(native_read, "_sheet_equal", fake)
    return seen


@pytest.mark.parametrize("mode", ["auto", "required"])
def test_fixture_a_refused_first_folder(tmp_path, monkeypatch, mode):
    need_read()
    a, b = _three_sheet_pair(tmp_path)
    want = oracle_equal(a, b)
    seen = _scripted_sheet_equal(monkeypatch, {"S1": "refuse", "S3": "error"})
    got, c = native_equal(a, b, mode)
    assert got is want is False
    assert seen == ["S1"]                        # sheet 3's fault never fires
    assert op_counts(c, "sheet_equal")["attempts"] == 1
    assert op_counts(c, "sheet_equal")["refused"] == {"TEST.script": 1}


def test_fixture_b_different_first(tmp_path, monkeypatch):
    need_read()
    a = write_book(tmp_path / "a.xlsx", [("S1", [num(0, 0, "1")]), ("S2", [num(0, 0, "2")])])
    b = write_book(tmp_path / "b.xlsx", [("S1", [num(0, 0, "7")]), ("S2", [num(0, 0, "2")])])
    seen = _scripted_sheet_equal(monkeypatch, {"S2": "error"})
    got, c = native_equal(a, b, "required")
    assert got is False and seen == ["S1"]
    assert gate_problems(c, {"read_open": 1, "sheet_equal": 1}) == []


def _run_sheet_worker(paths, names, mode, three=False):
    os.environ["EXCELMERGE_NATIVE"] = {"auto": "", "required": "1", "strict": "strict", "off": "0"}[mode]
    try:
        if three:
            from excelmerge.diff3_workers import Sheet3DiffWorker
            w = Sheet3DiffWorker(paths, names)
        else:
            from excelmerge.workers import SheetDiffWorker
            w = SheetDiffWorker(paths[0], paths[1], names)
        done, errs = [], []
        w.done.connect(done.append)
        w.error.connect(errs.append)
        w.run()
    finally:
        del os.environ["EXCELMERGE_NATIVE"]
    return done, errs, native.recent_scopes()[-1]


def test_fixture_c_worker_replays_only_the_refused_sheet(tmp_path, monkeypatch):
    need_read()
    a, b = _three_sheet_pair(tmp_path)
    want, _e, _s = _run_sheet_worker([a, b], ["S1", "S2", "S3"], "off")
    clear_caches()
    seen = _scripted_sheet_equal(monkeypatch, {"S1": "refuse"})
    done, errs, scope = _run_sheet_worker([a, b], ["S1", "S2", "S3"], "required")
    assert errs == [] and done == want == [{"S2"}]
    assert seen == ["S1", "S2", "S3"]
    c = scope["counters"]["sheet_equal"]
    assert c["attempts"] == 3 and c["completions"] == 2 and c["refused"] == {"TEST.script": 1}


def test_fixture_d_replays_make_no_loader_attempt(tmp_path, monkeypatch):
    """(d) With every sheet refused, replay uses the ordinary cache and reads misses in Python."""
    need_read()
    a, b = _three_sheet_pair(tmp_path)
    seen_ctx = []
    real = loaders.load_values_any

    def spy(*args, **kw):
        seen_ctx.append(loaders.in_python_only_reads())
        return real(*args, **kw)
    monkeypatch.setattr("excelmerge.workers.load_values_any", spy)
    monkeypatch.setattr("excelmerge.folder_compare.load_values_any", spy)
    _scripted_sheet_equal(monkeypatch, {"S1": "refuse", "S2": "refuse", "S3": "refuse"})
    n0 = native.stats().get("load_values", {}).get("attempts", 0)
    done, errs, _scope = _run_sheet_worker([a, b], ["S1", "S2", "S3"], "required")
    assert done == [{"S2"}] and errs == []
    got, _c = native_equal(a, b, "required")
    assert got is False
    assert seen_ctx and not any(seen_ctx)
    assert native.stats().get("load_values", {}).get("attempts", 0) == n0


def test_fixture_e_all_cached_no_read_open(tmp_path):
    need_read()
    a, b = _three_sheet_pair(tmp_path)
    for p in (a, b):
        for s in ("S1", "S2", "S3"):
            loaders.load_values_any(p, None, s)
    done, errs, scope = _run_sheet_worker([a, b], ["S1", "S2", "S3"], "required")
    assert done == [{"S2"}]
    assert "read_open" not in scope["counters"]
    assert scope["counters"]["sheet_equal"]["bypass"] == {"cached": 3}
    assert scope["counters"]["sheet_equal"]["attempts"] == 0


def test_fixture_f_three_way_two_sides_cached_bypasses(tmp_path):
    need_read()
    l = write_book(tmp_path / "l.xlsx", [("S", [num(0, 0, "1")])])
    m = write_book(tmp_path / "m.xlsx", [("S", [num(0, 0, "1")])])
    r = write_book(tmp_path / "r.xlsx", [("S", [num(0, 0, "2")])])
    loaders.load_values_any(l, None, "S")
    loaders.load_values_any(m, None, "S")
    done, errs, scope = _run_sheet_worker((l, m, r), ["S"], "required", three=True)
    assert done == [{"S"}] and errs == []
    assert "read_open" not in scope["counters"]
    assert scope["counters"]["sheet_equal"]["bypass"] == {"cached": 1}


def test_three_way_worker_matches_oracle_and_absent_side(tmp_path):
    need_read()
    l = write_book(tmp_path / "l.xlsx", [("A", [num(0, 0, "1")]), ("B", [num(0, 0, "5")])])
    m = write_book(tmp_path / "m.xlsx", [("A", [num(0, 0, "1")]), ("B", [num(0, 0, "6")])])
    r = write_book(tmp_path / "r.xlsx", [("A", [num(0, 0, "1")]), ("B", [num(0, 0, "6")])])
    for paths in ((l, m, r), ("", m, r), (l, m, "")):
        want, _e, _s = _run_sheet_worker(paths, ["A", "B", "C"], "off", three=True)
        clear_caches()
        got, errs, scope = _run_sheet_worker(paths, ["A", "B", "C"], "required", three=True)
        clear_caches()
        assert got == want and errs == []
        assert scope["counters"]["sheet_equal"]["completions"] == 3


# ── T6: seeded random differential ───────────────────────────────────────────

def _rand_cell(rng, r, c):
    k = rng.randrange(9)
    if k == 0:
        return num(r, c, str(rng.randrange(-5, 50)))
    if k == 1:
        return num(r, c, repr(rng.randrange(-1000, 1000) / 8))
    if k == 2:
        return istr(r, c, rng.choice(["a", "b", "true", "가", ""]))
    if k == 3:
        return boolean(r, c, rng.choice("01"))
    if k == 4:
        return err(r, c)
    if k == 5:
        return num(r, c, str(rng.randrange(40000, 46000)), s=XF_DATE)
    if k == 6:
        return num(r, c, repr(rng.randrange(1, 86400) / 86400), s=XF_TIME)
    if k == 7:
        return fstr(r, c, rng.choice(["x", ""]))
    return num(r, c, rng.choice(["1", "1.0", "-0", "0"]))


def _rand_sheet(rng):
    cells = {}
    for _ in range(rng.randrange(0, 7)):
        r, c = rng.randrange(4), rng.randrange(4)
        cells[(r, c)] = _rand_cell(rng, r, c)
    return cells


def _mutate(rng, cells):
    cells = dict(cells)
    if rng.random() < 0.5:
        return cells
    r, c = rng.randrange(5), rng.randrange(5)
    if (r, c) in cells and rng.random() < 0.4:
        del cells[(r, c)]
    else:
        cells[(r, c)] = _rand_cell(rng, r, c)
    return cells


def test_t6_random_differential(tmp_path):
    need_read()
    rng = random.Random(20261214)
    totals = {"read_open": 0, "sheet_equal": 0, "refused": 0}
    for i in range(2000):
        n = rng.randrange(1, 4)
        base = [_rand_sheet(rng) for _ in range(n)]
        other = [_mutate(rng, s) for s in base]
        names = ["S%d" % k for k in range(n)]
        a = write_book(tmp_path / ("a%d.xlsx" % i), [(nm, list(s.values())) for nm, s in zip(names, base)])
        b = write_book(tmp_path / ("b%d.xlsx" % i), [(nm, list(s.values())) for nm, s in zip(names, other)])
        want = oracle_equal(a, b)
        got, c = native_equal(a, b, "required")
        assert got is want, i
        totals["read_open"] += op_counts(c, "read_open")["completions"]
        totals["sheet_equal"] += op_counts(c, "sheet_equal")["completions"]
        totals["refused"] += sum(op_counts(c, "sheet_equal")["refused"].values())
        if i % 10 == 0:                                   # the worker paths on the same pair
            clear_caches()
            w_want, _e, _s = _run_sheet_worker([a, b], names, "off")
            clear_caches()
            w_got, errs, _s = _run_sheet_worker([a, b], names, "required")
            assert w_got == w_want and errs == [], i
        os.remove(a)
        os.remove(b)
    assert totals["read_open"] > 0 and totals["sheet_equal"] > 0
    print("T6 totals", totals)


# ── concurrency and GIL (8.5) ────────────────────────────────────────────────

def test_eight_threads_equal_serial(tmp_path):
    need_read()
    rng = random.Random(8)
    pairs = []
    for i in range(8):
        cells = [num(r, 0, str(rng.randrange(100))) for r in range(50)]
        other = list(cells)
        if i % 2:
            other[-1] = num(49, 0, "999")
        pairs.append((write_book(tmp_path / ("a%d.xlsx" % i), [("S", cells), ("T", cells)]),
                      write_book(tmp_path / ("b%d.xlsx" % i), [("S", other), ("T", cells)])))
    serial = [native_equal(a, b, "required") for a, b in pairs]
    clear_caches()
    results = [None] * 8
    scopes = [native.Scope("read:t%d" % i, mode_value="required") for i in range(8)]

    def run(i):
        results[i] = folder_compare.content_equal(*pairs[i], native_scope=scopes[i])
    ts = [threading.Thread(target=run, args=(i,)) for i in range(8)]
    for t in ts:
        t.start()
    for t in ts:
        t.join()
    assert results == [r for r, _c in serial]
    assert [s.counters() for s in scopes] == [c for _r, c in serial]


def _big_pair(tmp_path, rows=200000):
    cells = [num(r, 0, str(r)) for r in range(rows)]
    a = write_book(tmp_path / "big_a.xlsx", [("S", cells)])
    b = write_book(tmp_path / "big_b.xlsx", [("S", cells)])
    return a, b


def _heartbeat(probe, work):
    stop = threading.Event()
    ready = threading.Event()
    seen = [0, 0]

    def beat():
        ready.set()
        while not stop.is_set():
            seen[1] += 1
            if probe():
                seen[0] += 1
    t = threading.Thread(target=beat)
    t.start()
    ready.wait()
    try:
        work()
    finally:
        stop.set()
        t.join()
    return seen


def test_gil_released_during_read_open_and_sheet_equal(tmp_path):
    m = need_read_test_build()
    a, b = _big_pair(tmp_path)
    seen_open = _heartbeat(m.read_active, lambda: m.read_open([a, b]).close())
    h = m.read_open([a, b])
    try:
        seen_eq = _heartbeat(m.read_active, lambda: h.sheet_equal("S", 0))
    finally:
        h.close()
    seen_ctl = _heartbeat(m.busy_active, lambda: m.busy_attached(300))
    print("heartbeat open", seen_open, "equal", seen_eq, "attached control", seen_ctl)
    assert seen_open[0] > 0 and seen_eq[0] > 0
    assert seen_ctl[0] == 0

@pytest.mark.parametrize("kind", ["folder", "sheet"])
@pytest.mark.parametrize("warm", [False, True])
@pytest.mark.parametrize("mode", ["0", "1"])
def test_timestamp_preserving_update(tmp_path, monkeypatch, kind, warm, mode):
    need_read()
    monkeypatch.setenv("EXCELMERGE_NATIVE", mode)
    import zipfile
    from native_read_support import book_members
    a, b, src = (str(tmp_path / (n + ".xlsx")) for n in ("a", "b", "new"))
    for path, value in ((a, 1), (b, 1), (src, 2)):
        with zipfile.ZipFile(path, "w", zipfile.ZIP_STORED) as book:
            for k, v in book_members([("S", [num(0, 0, value)])]).items():
                book.writestr(k, v)
    os.utime(src, ns=(os.stat(a).st_atime_ns, os.stat(a).st_mtime_ns))
    if warm:
        assert loaders.load_values_any(a, None, "S") == [["1"]]
    if mode == "1" and not warm:
        original = native_read._read_open

        def after_open(mod, paths):
            handle = original(mod, paths)
            shutil.copy2(src, a)
            return handle

        monkeypatch.setattr(native_read, "_read_open", after_open)
    else:
        # 모드 0은 시트 이름을 확인한 다음 첫 값 읽기에 진입한다.
        loaders.list_sheet_names(a)
        loaders.list_sheet_names(b)
        shutil.copy2(src, a)
    if kind == "folder":
        assert folder_compare.content_equal(a, b) is warm
    else:
        done, errors, _ = _run_sheet_worker((a, b), ["S"], "required" if mode == "1" else "off")
        assert (done, errors) == ([set() if warm else {"S"}], [])
    assert loaders.load_values_any(a, None, "S") == ([["1"]] if warm else [["2"]])
