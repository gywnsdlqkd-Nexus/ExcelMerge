import os
import threading
import zipfile

import pytest

from excelmerge import folder_compare, loaders, native, native_read
from excelmerge.diff3_workers import Sheet3DiffWorker
from excelmerge.workers import SheetDiffWorker
from native_read_support import book_members, clear_caches, need_read, num


@pytest.fixture(autouse=True)
def cold(monkeypatch):
    need_read()
    clear_caches()
    monkeypatch.setenv("EXCELMERGE_NATIVE", "1")
    yield
    clear_caches()
    assert not loaders._comparisons


def book(path, values):
    path.parent.mkdir(exist_ok=True)
    with zipfile.ZipFile(path, "w") as archive:
        for k, v in book_members([(s, [num(0, 0, val)]) for s, val in values.items()]).items():
            archive.writestr(k, v)
        archive.comment = path.parent.name.encode()
    os.utime(path, ns=(1700000000000000000,) * 2)
    return str(path)


def compare(kind, paths, names):
    if kind == "content":
        return folder_compare.content_equal(*paths[:2])
    if kind == "folder":
        entries = folder_compare.compare_folders(*(os.path.dirname(p) for p in paths[:2]))
        same = entries[0].status == "same"
        assert list(folder_compare._pair_equal_cache.values()) == [same]
        return same
    worker = (SheetDiffWorker(*paths[:2], names) if kind == "sheet"
              else Sheet3DiffWorker(paths, names))
    done, errors = [], []
    worker.done.connect(done.append)
    worker.error.connect(errors.append)
    worker.run()
    assert not errors and len(done) == 1
    return not done[0]


@pytest.mark.parametrize("kind", ["content", "folder", "sheet", "sheet3"])
@pytest.mark.parametrize("side", [0, 1])
@pytest.mark.parametrize("prior", [1, 2])
@pytest.mark.parametrize("phase", ["before", "during", "evicted"])
def test_overlapping_owner(tmp_path, monkeypatch, kind, side, prior, phase):
    paths = [tmp_path / p / "x.xlsx" for p in "abc"]
    for i, path in enumerate(paths):
        book(path, {"S": prior if i == side else 1})
    ready, release = threading.Event(), threading.Event()
    owner_result, reasons = [], []
    orig_bypass = native.Scope.bypass

    def bypass(scope, op, reason):
        reasons.append(reason)
        orig_bypass(scope, op, reason)

    monkeypatch.setattr(native.Scope, "bypass", bypass)

    def progress(*_):
        ready.set()
        if not release.wait(10):
            raise TimeoutError()

    path = paths[side]
    owner = threading.Thread(target=lambda: owner_result.append(loaders.load_values_any(str(path), progress, "S")))

    def start():
        owner.start()
        assert ready.wait(10)
        book(path, {"S": 3 - prior})
        event = loaders._values_loading[loaders._values_cache_key(str(path), "S")]
        wait = event.wait

        def wake(*args):
            release.set()
            return wait(*args)

        monkeypatch.setattr(event, "wait", wake)
        if phase == "evicted":
            release.set()
            owner.join(10)
            for i in range(loaders._VALUES_CACHE_MAX):
                filler = book(tmp_path / ("f%d.xlsx" % i), {"S": 1})
                loaders.load_values_any(filler, None, "S")
            assert loaders.cached_values(str(path), "S") is None

    try:
        if phase == "before":
            start()
        else:
            equal = native_read._sheet_equal

            def overlap(*args):
                result = equal(*args)
                start()
                return result

            monkeypatch.setattr(native_read, "_sheet_equal", overlap)
        same = compare(kind, list(map(str, paths)), ["S"])
        assert release.is_set()
        assert same == (prior == (2 if phase == "evicted" else 1))
        assert "in_flight" in reasons
    finally:
        release.set()
        if owner.ident is not None:
            owner.join(10)
    assert not owner.is_alive() and owner_result == [[[str(prior)]]]


@pytest.mark.parametrize("kind", ["content", "folder", "sheet", "sheet3"])
def test_open_refusal_retains_cached_operand(tmp_path, monkeypatch, kind):
    paths = [tmp_path / p / "x.xlsx" for p in "abc"]
    for p in paths:
        book(p, {"First": 1, "S": 1})

    def refuse(*_):
        assert loaders.load_values_any(str(paths[0]), None, "S") == [["1"]]
        book(paths[0], {"First": 1, "S": 2})
        raise native.NativeRefused("R.open")

    monkeypatch.setattr(native_read, "_read_open", refuse)
    assert compare(kind, list(map(str, paths)), ["First", "S"])


@pytest.mark.parametrize("strict", [False, True])
def test_registration_released_on_error(tmp_path, monkeypatch, strict):
    paths = [book(tmp_path / p / "x.xlsx", {"S": 1}) for p in "ab"]

    class Interrupt(BaseException):
        pass

    def fail(*_):
        if strict:
            raise native.NativeRefused("TEST.strict")
        raise Interrupt()

    monkeypatch.setattr(native_read, "_sheet_equal", fail)
    monkeypatch.setenv("EXCELMERGE_NATIVE", "strict")
    with pytest.raises(native.NativeRequiredError if strict else Interrupt):
        compare("content", paths, ["S"])
    assert not loaders._comparisons


@pytest.mark.parametrize("kind", ["content", "folder", "sheet", "sheet3"])
@pytest.mark.parametrize("capacity", [6, 32])
def test_unchanged_mtime_with_later_cached_sheet(tmp_path, monkeypatch, kind, capacity):
    monkeypatch.setattr(loaders, "_VALUES_CACHE_MAX", capacity)
    paths = [tmp_path / p / "x.xlsx" for p in "abc"]
    values = dict.fromkeys(("A", "B", "C", "Last"), 1)
    for path in paths:
        book(path, values)
    assert loaders.load_values_any(str(paths[0]), None, "Last") == [["1"]]
    book(paths[0], dict(values, Last=2))
    assert compare(kind, list(map(str, paths)), list(values)) == (kind.startswith("sheet") or capacity == 32)



@pytest.mark.parametrize("kind", ["content", "folder"])
@pytest.mark.parametrize("start", ["natural", "cold", "warm"])
def test_comparison_does_not_populate_value_cache(tmp_path, monkeypatch, kind, start):
    monkeypatch.setattr(loaders, "_VALUES_CACHE_MAX", 32)
    paths = [tmp_path / p / "x.xlsx" for p in "ab"]
    for p in paths:
        book(p, {"S": 1})
    arguments = list(map(str, paths))
    assert compare("content", arguments, ["S"])
    if start == "warm":
        for p in arguments:
            loaders.load_values_any(p, None, "S")
    elif start == "cold":
        loaders.clear_values_cache()
    book(paths[0], {"S": 2})
    assert compare(kind, arguments, ["S"]) == (start == "warm")


@pytest.mark.parametrize("kind", ["content", "folder"])
def test_folder_observes_load_of_later_sheet_before_early_return(tmp_path, monkeypatch, kind):
    paths = [tmp_path / p / "x.xlsx" for p in "ab"]
    for p in paths:
        book(p, {"A": 1, "B": 1})
    called = []
    equal = native_read._sheet_equal

    def inject(*args):
        result = equal(*args)
        assert loaders.load_values_any(str(paths[0]), None, "B") == [["1"]]
        book(paths[0], {"A": 2, "B": 1})
        called.append(args[2])
        return result

    monkeypatch.setattr(native_read, "_sheet_equal", inject)
    assert not compare(kind, list(map(str, paths)), ["A", "B"])
    assert called == ["A"]


def test_open_selects_an_older_cached_timestamp(tmp_path, monkeypatch):
    left, right = (tmp_path / p / "x.xlsx" for p in "ab")
    book(left, {"S": 1})
    book(right, {"S": 1})
    assert loaders.load_values_any(str(left), None, "S") == [["1"]]
    book(left, {"S": 2})
    os.utime(left, ns=(1800000000000000000,) * 2)
    original = native_read._read_open

    def open_old_key(*args):
        os.utime(left, ns=(1700000000000000000,) * 2)
        return original(*args)

    monkeypatch.setattr(native_read, "_read_open", open_old_key)
    assert compare("content", [str(left), str(right)], ["S"])


def test_independent_verifier_read_is_visible_to_comparison(tmp_path, monkeypatch):
    left, right = (book(tmp_path / p / "x.xlsx", {"S": 1}) for p in "ab")
    ready, release = threading.Event(), threading.Event()
    data = []

    def progress(*_):
        ready.set()
        assert release.wait(10)

    def verify():
        with loaders.python_only_reads():
            data.append(loaders.load_values_any(left, progress, "S"))

    owner = threading.Thread(target=verify)
    owner.start()
    try:
        assert ready.wait(10)
        scope = native.Scope("read:test", mode_value="required")
        assert folder_compare.content_equal(left, right, native_scope=scope)
        assert scope.counters()["sheet_equal"]["bypass"] == {"in_flight": 1}
    finally:
        release.set()
        owner.join(10)
    assert not owner.is_alive() and data == [[["1"]]]
    assert not loaders._verifier_reads
