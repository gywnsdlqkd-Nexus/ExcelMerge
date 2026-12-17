# -*- coding: utf-8 -*-
"""Read port A, step R6 (read design memo v2, sections 8.1-8.4, 12.3).

Fault injection (test variant only) through the real callers, the mode matrix of 8.3,
NativeRequiredError never turned into False / "changed", the required-mode negative run
(read functions missing while saves still run natively), scopes and the port switch.
Synthetic workbooks only.
"""
import os

import pytest

from native_read_support import (
    clear_caches, gate_problems, need_read, need_read_test_build, num, op_counts, write_book,
)

from excelmerge import folder_compare, native


@pytest.fixture(autouse=True)
def _clean(monkeypatch):
    monkeypatch.delenv("EXCELMERGE_NATIVE_TEST_FAULT", raising=False)
    monkeypatch.delenv("EXCELMERGE_NATIVE_OPS_OFF", raising=False)
    clear_caches()
    yield
    clear_caches()


ENV = {"auto": "", "1": "1", "strict": "strict", "0": "0"}


def _pair(tmp_path, diff=False):
    a = write_book(tmp_path / "a.xlsx", [("S1", [num(0, 0, "1")]), ("S2", [num(0, 0, "2")])])
    b = write_book(tmp_path / "b.xlsx", [("S1", [num(0, 0, "1")]), ("S2", [num(0, 0, "3" if diff else "2")])])
    return a, b


def _worker(kind, paths, names):
    if kind == "sheet":
        from excelmerge.workers import SheetDiffWorker
        return SheetDiffWorker(paths[0], paths[1], names)
    if kind == "sheet3":
        from excelmerge.diff3_workers import Sheet3DiffWorker
        return Sheet3DiffWorker(paths, names)
    from excelmerge.workers import FolderScanWorker
    return FolderScanWorker(*paths)


def _run(w):
    out = {"done": [], "refined": [], "error": []}
    w.done.connect(out["done"].append)
    w.error.connect(out["error"].append)
    if hasattr(w, "refined"):
        w.refined.connect(out["refined"].append)
    w.run()
    out["done"] = [[(e.rel_path, e.status) for e in d] if isinstance(d, list) else d for d in out["done"]]
    return out


def _setup(kind, tmp_path, diff=True):
    if kind == "folder":
        da, db = tmp_path / "A", tmp_path / "B"
        da.mkdir()
        db.mkdir()
        write_book(da / "x.xlsx", [("S1", [num(0, 0, "1")]), ("S2", [num(0, 0, "2")])])
        write_book(db / "x.xlsx", [("S1", [num(0, 0, "1.0")]), ("S2", [num(0, 0, "2")])])   # bytes differ, values equal
        write_book(da / "y.xlsx", [("S1", [num(0, 0, "1")])])
        write_book(db / "y.xlsx", [("S1", [num(0, 0, "5")])])
        return (str(da), str(db)), None
    a, b = _pair(tmp_path, diff)
    if kind == "sheet3":
        m = write_book(tmp_path / "m.xlsx", [("S1", [num(0, 0, "1")]), ("S2", [num(0, 0, "2")])])
        return (a, m, b), ["S1", "S2"]
    return (a, b), ["S1", "S2"]


def _expected(kind, tmp_path):
    paths, names = _setup(kind, tmp_path)
    os.environ["EXCELMERGE_NATIVE"] = "0"
    try:
        clear_caches()
        out = _run(_worker(kind, paths, names))
    finally:
        del os.environ["EXCELMERGE_NATIVE"]
    clear_caches()
    return paths, names, out


@pytest.mark.parametrize("kind", ["sheet", "sheet3", "folder"])
@pytest.mark.parametrize("fault", ["read_open:refuse", "sheet_equal:refuse", "read_open:error",
                                   "sheet_equal:error", "sheet_equal:panic", "read_open:panic"])
@pytest.mark.parametrize("mode", ["auto", "1", "strict"])
def test_faults_through_real_workers(tmp_path, monkeypatch, kind, fault, mode):
    need_read_test_build()
    paths, names, want = _expected(kind, tmp_path)
    assert want["error"] == []
    monkeypatch.setenv("EXCELMERGE_NATIVE_TEST_FAULT", fault)
    monkeypatch.setenv("EXCELMERGE_NATIVE", ENV[mode])
    out = _run(_worker(kind, paths, names))
    refusal = fault.endswith(":refuse")
    must_raise = mode == "strict" or (mode == "1" and not refusal)
    scope = native.recent_scopes()[-1]
    assert scope["label"].startswith("read:")
    op = fault.split(":")[0]
    c = op_counts(scope["counters"], op)
    if must_raise:
        assert len(out["error"]) == 1 and "native" in out["error"][0], out
        if kind == "folder":
            assert out["done"] == want["done"] and out["refined"] == []
        else:
            assert out["done"] == []
    else:
        assert out["error"] == []
        assert out["done"] == want["done"] and out["refined"] == want["refined"]
        if refusal:
            assert c["refused"] == {"TEST.refuse": c["attempts"]} and c["attempts"] > 0
        else:
            assert sum(c["error"].values()) == c["attempts"] > 0


@pytest.mark.parametrize("mode", ["auto", "1", "strict"])
def test_content_equal_fault_matrix(tmp_path, monkeypatch, mode):
    need_read_test_build()
    a, b = _pair(tmp_path, diff=True)
    for fault, raises_in in (("sheet_equal:refuse", {"strict"}), ("sheet_equal:error", {"1", "strict"}),
                             ("read_open:panic", {"1", "strict"})):
        clear_caches()
        monkeypatch.setenv("EXCELMERGE_NATIVE_TEST_FAULT", fault)
        s = native.Scope("read:t", mode_value={"auto": "auto", "1": "required", "strict": "strict"}[mode])
        if mode in raises_in:
            with pytest.raises(native.NativeRequiredError):
                folder_compare.content_equal(a, b, native_scope=s)
        else:
            assert folder_compare.content_equal(a, b, native_scope=s) is False


def test_required_mode_negative_run_without_read_functions(tmp_path, monkeypatch):
    """Mode 1 with a discovered module lacking read_open: the read callers raise
    NativeRequiredError (incompatible), while a two-way save in the same process still
    completes natively."""
    m = need_read()
    from native_s1_support import run_two_way, xlsx

    class NoRead:
        def __getattr__(self, name):
            if name in ("read_open", "load_values"):
                raise AttributeError(name)
            return getattr(m, name)
    d = native.discover()
    monkeypatch.setattr(d, "module", NoRead())
    monkeypatch.setenv("EXCELMERGE_NATIVE", "1")
    a, b = _pair(tmp_path, diff=True)
    out = _run(_worker("sheet", (a, b), ["S1", "S2"]))
    assert len(out["error"]) == 1 and out["done"] == []
    c = native.recent_scopes()[-1]["counters"]["read_open"]
    assert c["incompatible"] == 1
    with pytest.raises(native.NativeRequiredError):
        folder_compare.content_equal(a, b, native_scope=native.Scope("read:t"))
    sa = xlsx(tmp_path / "sa.xlsx", {"S": [["k", "v"], ["1", "x"]]})
    sb = xlsx(tmp_path / "sb.xlsx", {"S": [["k", "v"], ["1", "y"]]})
    from excelmerge import loaders
    with loaders.python_only_reads():          # the diff inputs are read in Python; the save is native
        done, errs = run_two_way(sa, sb, "S")
    assert errs == [] and done
    save = [s for s in native.recent_scopes() if s["label"].startswith("two-way")][-1]
    assert save["counters"]["order_scan"]["completions"] > 0


@pytest.mark.parametrize("mode", ["0", "auto", "1", "strict"])
def test_port_switch_disables_read_equal_in_every_mode(tmp_path, monkeypatch, mode):
    a, b = _pair(tmp_path, diff=True)
    monkeypatch.setenv("EXCELMERGE_NATIVE", ENV[mode])
    monkeypatch.setenv("EXCELMERGE_NATIVE_OPS_OFF", "read_equal")
    s = native.Scope("read:t")
    assert folder_compare.content_equal(a, b, native_scope=s) is False
    want = "off" if mode == "0" else "disabled"
    assert s.counters() == {"read_open": dict(op_counts({}, "x"), bypass={want: 1})}


def test_port_switch_load_values_off_keeps_read_equal(tmp_path, monkeypatch):
    need_read()
    a, b = _pair(tmp_path)
    monkeypatch.setenv("EXCELMERGE_NATIVE_OPS_OFF", "load_values")
    s = native.Scope("read:t", mode_value="required")
    assert folder_compare.content_equal(a, b, native_scope=s) is True
    assert gate_problems(s.counters(), {"read_open": 1, "sheet_equal": 2}) == []


def test_scope_snapshot_holds_when_env_changes(tmp_path, monkeypatch):
    need_read()
    a, b = _pair(tmp_path)
    monkeypatch.setenv("EXCELMERGE_NATIVE", "0")
    s = native.Scope("read:t")
    monkeypatch.setenv("EXCELMERGE_NATIVE", "strict")
    monkeypatch.setenv("EXCELMERGE_NATIVE_OPS_OFF", "read_equal")
    assert folder_compare.content_equal(a, b, native_scope=s) is True
    assert s.mode == "off" and s.counters()["read_open"]["bypass"] == {"off": 1}


def test_helper_scopes_are_never_finished(tmp_path):
    need_read()
    a, b = _pair(tmp_path)
    n0 = len(native.recent_scopes())
    assert folder_compare.content_equal(a, b) is True          # standalone scope
    assert len(native.recent_scopes()) == n0


def test_compare_folders_deep_owns_one_scope(tmp_path, monkeypatch):
    need_read()
    monkeypatch.setenv("EXCELMERGE_NATIVE", "1")
    (da, db), _ = _setup("folder", tmp_path)
    n0 = native.Scope("marker", mode_value="off").scope_id
    entries = folder_compare.compare_folders(da, db, deep=True)
    clear_caches()
    monkeypatch.setenv("EXCELMERGE_NATIVE", "0")
    want = folder_compare.compare_folders(da, db, deep=True)
    assert [(e.rel_path, e.status) for e in entries] == [(e.rel_path, e.status) for e in want]
    new = [s for s in native.recent_scopes() if s["scope_id"] > n0]
    assert [s["label"] for s in new] == ["read:folder-deep", "read:folder-deep"]
    assert gate_problems(new[0]["counters"], {"read_open": 2, "sheet_equal": 3}) == []
