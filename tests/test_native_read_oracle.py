# -*- coding: utf-8 -*-
"""Read port, step R2 (read design memo v2, sections 2, 7.4, 8.3, 12.1).

- mode 0 oracle tests that pin the Python behavior the ports must keep (2.2, 2.4);
- the gate code with its known-answer negative variants (all-cache, all-refusal must fail);
- the Python-only read context, the provenance-tagged values cache and the save verifier
  that reads "before" and "after" only through the Python pipeline (RR1-01), through the
  real two-way save path.
Synthetic workbooks only. Oracle values come from the unchanged Python pipeline with empty
caches (memo 12.1).
"""
import os
import threading
import time

import pytest

from native_read_support import (
    XF_DATE, boolean, clear_caches, err, gate_problems, istr, need_read, need_read_test_build,
    num, oracle_values, styled_empty, write_book,
)

from excelmerge import folder_compare, loaders, native, xlsx_writer


@pytest.fixture(autouse=True)
def _clean():
    clear_caches()
    yield
    clear_caches()


# ── 2.4 / 2.2 pins (mode 0, oracle only) ──────────────────────────────────────

def test_p1_values(tmp_path):
    cells = [num(0, i, v) for i, v in enumerate(["1.5", "3", "1E-05", "0.30000000000000004", "-0",
                                                  "abc", " 12 ", "0x10", "+5", "5e-324"])]
    cells += [err(1, 0, "#DIV/0!"), err(1, 1, "#N/A"), boolean(1, 2, "1"), boolean(1, 3, "0"),
              boolean(1, 4, "true"), istr(1, 5, "a\r\nb")]
    p = write_book(tmp_path / "p1.xlsx", [("S", cells)])
    assert oracle_values(p, "S") == [
        ["1.5", "3", "1e-05", "0.30000000000000004", "0", "abc", " 12 ", "0x10", "5", "5e-324"],
        # observed: the literal CR LF of an inline string reads as LF (same engine natively)
        ["#DIV/0!", "#N/A", "true", "false", "true", "a\nb", "", "", "", ""]]


def test_p1_nonfinite_leaves_calamine(tmp_path, monkeypatch):
    monkeypatch.setenv("EXCELMERGE_NATIVE", "0")         # an oracle pin (mode 0)
    p = write_book(tmp_path / "inf.xlsx", [("S", [num(0, 0, "INF"), num(0, 1, "2")])])
    with pytest.raises(OverflowError):
        loaders._load_values_calamine(p, "S")
    with pytest.raises(ValueError):      # the openpyxl fallback fails too on this file
        oracle_values(p, "S")
    q = write_book(tmp_path / "inf2.xlsx", [("S", [num(0, 0, "INF"), num(0, 1, "2")])])
    assert folder_compare.content_equal(p, q) is False     # any exception -> False


def test_p2_dates(tmp_path):
    p = write_book(tmp_path / "d.xlsx", [("S", [num(0, 0, "45000", s=XF_DATE), num(0, 1, "1", s=XF_DATE),
                                                num(0, 2, "60", s=XF_DATE), num(0, 3, "0.25", s=XF_DATE)])])
    assert oracle_values(p, "S") == [["2023-03-15", "1900-01-01", "1900-02-28", "06:00:00"]]


def test_p3_geometry_and_p5_trailing_error(tmp_path):
    p = write_book(tmp_path / "g.xlsx", [("S", [num(2, 2, "3"), styled_empty(4, 4),
                                                (5, 1, '<c r="B6"><v></v></c>')]),
                                         ("E", [num(2, 2, "3"), styled_empty(4, 4), err(3, 5)]),
                                         ("Empty", [])])
    assert oracle_values(p, "S") == [["", "", ""], ["", "", ""], ["", "", "3"]]
    e = oracle_values(p, "E")
    assert len(e) == 4 and all(len(r) == 6 for r in e) and e[2][2] == "3" and e[3][5] == "#N/A"
    assert oracle_values(p, "Empty") == []
    assert oracle_values(p, "missing") == []
    assert oracle_values(p, None) == oracle_values(p, "S")


def test_p5_chartsheet_reads_empty(tmp_path):
    p = write_book(tmp_path / "c.xlsx", [("Chart1", "chart"), ("D", [num(0, 0, "1")])])
    assert oracle_values(p, "Chart1") == []
    assert loaders.list_sheet_names(p) == ["Chart1", "D"]


def test_sheet_names_entities_and_order(tmp_path):
    p = write_book(tmp_path / "n.xlsx", [("A&B", [num(0, 0, "1")]), ("x<y", [num(0, 0, "2")])])
    assert loaders.list_sheet_names(p) == ["A&B", "x<y"]


def test_content_equal_quirks_mode0(tmp_path, monkeypatch):
    """2.2: text comparison quirks of the oracle (number 1 == text "1", True == "true",
    date == its ISO text, error == its text, missing sheet == empty sheet)."""
    monkeypatch.setenv("EXCELMERGE_NATIVE", "0")
    a = write_book(tmp_path / "a.xlsx", [("S", [num(0, 0, "1"), boolean(0, 1, "1"),
                                                num(0, 2, "45000", s=XF_DATE), err(0, 3), num(0, 4, "9")])])
    b = write_book(tmp_path / "b.xlsx", [("S", [istr(0, 0, "1"), istr(0, 1, "true"),
                                                istr(0, 2, "2023-03-15"), istr(0, 3, "#N/A"), num(0, 4, "9")])])
    assert folder_compare.content_equal(a, b) is True
    c = write_book(tmp_path / "c.xlsx", [("S", [num(0, 0, "1"), num(0, 1, "2")])])
    d = write_book(tmp_path / "d.xlsx", [("S", [num(0, 0, "1")])])
    assert folder_compare.content_equal(c, d) is False
    assert loaders.load_values_any(c, None, "nope") == [] == loaders.load_values_any(d, None, "nope2")


# ── provenance cache and the Python-only context (6.3) ────────────────────────

def test_cache_entries_carry_provenance(tmp_path, monkeypatch):
    p = write_book(tmp_path / "p.xlsx", [("S", [num(0, 0, "1")])])
    monkeypatch.setenv("EXCELMERGE_NATIVE", "0")
    assert loaders.load_values_any(p, None, "S") == [["1"]]
    data, prov = loaders.cached_values(p, "S")
    assert data == [["1"]] and prov == loaders.PROV_PY
    clear_caches()
    need_read()
    monkeypatch.setenv("EXCELMERGE_NATIVE", "1")
    assert loaders.load_values_any(p, None, "S") == [["1"]]
    assert loaders.cached_values(p, "S") == ([["1"]], loaders.PROV_NATIVE)


def _seed(path, sheet, data, prov):
    key = loaders._values_cache_key(path, sheet)
    with loaders._values_cache_lock:
        loaders._store_values(key, data, prov)


def test_python_only_ignores_native_entries(tmp_path):
    p = write_book(tmp_path / "p.xlsx", [("S", [num(0, 0, "1")])])
    _seed(p, "S", [["WRONG"]], loaders.PROV_NATIVE)
    assert loaders.load_values_any(p, None, "S") == [["WRONG"]]        # normal context: any entry
    with loaders.python_only_reads():
        assert loaders.load_values_any(p, None, "S") == [["1"]]        # Python pipeline
    assert loaders.cached_values(p, "S") == ([["WRONG"]], loaders.PROV_NATIVE)   # not overwritten


def test_python_only_uses_py_entries_and_stores_if_absent(tmp_path):
    p = write_book(tmp_path / "p.xlsx", [("S", [num(0, 0, "1")])])
    _seed(p, "S", [["CACHED"]], loaders.PROV_PY)
    with loaders.python_only_reads():
        assert loaders.load_values_any(p, None, "S") == [["CACHED"]]
    clear_caches()
    with loaders.python_only_reads():
        assert loaders.load_values_any(p, None, "S") == [["1"]]
    assert loaders.cached_values(p, "S") == ([["1"]], loaders.PROV_PY)


def test_python_only_never_waits_on_in_flight(tmp_path):
    p = write_book(tmp_path / "p.xlsx", [("S", [num(0, 0, "1")])])
    key = loaders._values_cache_key(p, "S")
    ev = threading.Event()
    with loaders._values_cache_lock:
        loaders._values_loading[key] = ev        # an in-flight load that never finishes
    try:
        t0 = time.monotonic()
        with loaders.python_only_reads():
            assert loaders.load_values_any(p, None, "S") == [["1"]]
        assert time.monotonic() - t0 < 5
        with loaders._values_cache_lock:
            assert loaders._values_loading.get(key) is ev     # not registered, not removed
    finally:
        with loaders._values_cache_lock:
            loaders._values_loading.pop(key, None)
        ev.set()


def test_python_only_context_is_per_thread_and_nests():
    assert not loaders.in_python_only_reads()
    seen = []
    with loaders.python_only_reads():
        with loaders.python_only_reads():
            assert loaders.in_python_only_reads()
        assert loaders.in_python_only_reads()
        t = threading.Thread(target=lambda: seen.append(loaders.in_python_only_reads()))
        t.start()
        t.join()
    assert seen == [False] and not loaders.in_python_only_reads()


# ── save verifier reads only through the Python pipeline (7.4, AC12) ──────────

def _save_fixture(tmp_path):
    return write_book(tmp_path / "t.xlsx", [("S", [num(0, 0, "111"), num(1, 1, "1")])])


def _wrong_a1_writer(monkeypatch):
    real = xlsx_writer._patch_sheet_xml

    def patched(data, *a, **kw):
        return real(data, *a, **kw).replace(b"<v>111</v>", b"<v>999</v>")
    monkeypatch.setattr(xlsx_writer, "_patch_sheet_xml", patched)


@pytest.mark.parametrize("mode", ["0", "", "1", "strict"])
def test_poisoned_native_before_is_not_trusted(tmp_path, monkeypatch, mode):
    """(1) A native-tagged "before" with a wrong untouched A1 and an output carrying the
    same wrong A1: the save is rejected before replacement."""
    if mode in ("1", "strict"):
        need_read()
    monkeypatch.setenv("EXCELMERGE_NATIVE", mode) if mode else monkeypatch.delenv("EXCELMERGE_NATIVE", raising=False)
    p = _save_fixture(tmp_path)
    before = open(p, "rb").read()
    _seed(p, "S", [["999", ""], ["", "1"]], loaders.PROV_NATIVE)
    _wrong_a1_writer(monkeypatch)
    n0 = native.stats().get("load_values", {}).get("attempts", 0)
    with pytest.raises(ValueError, match="저장 결과를 확인하는 중 오류"):
        xlsx_writer._write_patches_to_file(p, {"B2": "5"}, sheet_name="S")
    assert open(p, "rb").read() == before
    assert not [n for n in os.listdir(tmp_path) if n.endswith(".tmp_merge")]
    assert native.stats().get("load_values", {}).get("attempts", 0) == n0


def test_poisoned_py_before_shows_the_test_discriminates(tmp_path, monkeypatch):
    """Known-answer control: the same poison tagged "py" (today's trust model) is accepted,
    so the rejection above comes from the provenance rule, not from another check."""
    monkeypatch.setenv("EXCELMERGE_NATIVE", "0")
    p = _save_fixture(tmp_path)
    _seed(p, "S", [["999", ""], ["", "1"]], loaders.PROV_PY)
    _wrong_a1_writer(monkeypatch)
    xlsx_writer._write_patches_to_file(p, {"B2": "5"}, sheet_name="S")
    clear_caches()
    assert oracle_values(p, "S") == [["999", ""], ["", "5"]]


@pytest.mark.parametrize("mode", ["", "1", "strict"])
def test_real_before_is_accepted(tmp_path, monkeypatch, mode):
    """(2) The same save with the real source value is accepted; (3) no load_values
    attempt during the before/after reads."""
    if mode in ("1", "strict"):
        need_read()
    monkeypatch.setenv("EXCELMERGE_NATIVE", mode) if mode else monkeypatch.delenv("EXCELMERGE_NATIVE", raising=False)
    p = _save_fixture(tmp_path)
    _seed(p, "S", [["111", ""], ["", "1"]], loaders.PROV_NATIVE)
    n0 = native.stats().get("load_values", {}).get("attempts", 0)
    xlsx_writer._write_patches_to_file(p, {"B2": "5"}, sheet_name="S")
    clear_caches()
    assert oracle_values(p, "S") == [["111", ""], ["", "5"]]
    assert native.stats().get("load_values", {}).get("attempts", 0) == n0


@pytest.mark.parametrize("mode", ["1", "strict"])
def test_two_way_worker_keeps_one_save_scope(tmp_path, monkeypatch, mode):
    """(4) The S1 save gate (one scope per save) is unchanged while a read scope finishes
    in between."""
    from native_s1_support import run_two_way, xlsx
    need_read()
    monkeypatch.setenv("EXCELMERGE_NATIVE", mode)
    a = xlsx(tmp_path / "a.xlsx", {"S": [["k", "v"], ["1", "x"], ["2", "y"]]})
    b = xlsx(tmp_path / "b.xlsx", {"S": [["k", "v"], ["1", "x"], ["2", "z"]]})
    from excelmerge import selfcheck
    n0 = native.Scope("marker", mode_value="off").scope_id
    s = native.Scope("read:between")
    folder_compare.content_equal(a, b, native_scope=s)
    s.finish()
    done, errs = run_two_way(a, b, "S")
    assert errs == [] and done
    saves = [x for x in selfcheck._save_scopes() if x["scope_id"] > n0]
    assert len(saves) == 1 and saves[0]["label"].startswith("two-way")


# ── gate code and its known-answer negative variants (8.3) ────────────────────

def _pair(tmp_path, n=3, diff=False):
    sheets_a = [("S%d" % i, [num(0, 0, str(i)), istr(0, 1, "t")]) for i in range(n)]
    sheets_b = [("S%d" % i, [num(0, 0, str(i + (1 if diff and i == n - 1 else 0))), istr(0, 1, "t")])
                for i in range(n)]
    return (write_book(tmp_path / "a.xlsx", sheets_a), write_book(tmp_path / "b.xlsx", sheets_b))


def test_gate_passes_on_a_supported_case(tmp_path):
    need_read()
    a, b = _pair(tmp_path)
    s = native.Scope("read:gate", mode_value="required")
    assert folder_compare.content_equal(a, b, native_scope=s) is True
    assert gate_problems(s.counters(), {"read_open": 1, "sheet_equal": 3}) == []


def test_gate_fails_on_all_cache_variant(tmp_path):
    """Every sheet cached on both sides: the sheet worker makes no native call, so a gate
    that expects native completions must fail."""
    need_read()
    from excelmerge.workers import SheetDiffWorker
    a, b = _pair(tmp_path)
    for p in (a, b):
        for i in range(3):
            loaders.load_values_any(p, None, "S%d" % i)
    os.environ["EXCELMERGE_NATIVE"] = "1"
    try:
        w = SheetDiffWorker(a, b, ["S0", "S1", "S2"])
        got = []
        w.done.connect(got.append)
        w.run()
    finally:
        del os.environ["EXCELMERGE_NATIVE"]
    assert got == [set()]
    scope = native.recent_scopes()[-1]
    assert scope["label"] == "read:sheet-diff"
    assert gate_problems(scope["counters"], {"read_open": 1, "sheet_equal": 3}) != []
    assert scope["counters"]["sheet_equal"]["bypass"] == {"cached": 3}


def test_gate_fails_on_all_refusal_variant(tmp_path, monkeypatch):
    need_read_test_build()
    a, b = _pair(tmp_path)
    monkeypatch.setenv("EXCELMERGE_NATIVE_TEST_FAULT", "sheet_equal:refuse")
    s = native.Scope("read:gate", mode_value="required")
    assert folder_compare.content_equal(a, b, native_scope=s) is True      # replayed in Python
    assert s.counters()["sheet_equal"]["refused"] == {"TEST.refuse": 1}
    assert gate_problems(s.counters(), {"read_open": 1, "sheet_equal": 3}) != []
