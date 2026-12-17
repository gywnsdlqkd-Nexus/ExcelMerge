import threading
from concurrent.futures import ThreadPoolExecutor

import pytest

from excelmerge import folder_compare, loaders, native_read
from test_native_read_overlap import book
from native_read_support import clear_caches, need_read


@pytest.mark.parametrize("before,after", [(1, 2), (2, 1)])
def test_second_native_comparison_sees_disk(tmp_path, monkeypatch, before, after):
    need_read()
    monkeypatch.setenv("EXCELMERGE_NATIVE", "strict")
    clear_caches()
    left = tmp_path / "left.xlsx"
    right = book(tmp_path / "right.xlsx", {"S": 1})
    book(left, {"S": before})
    size, stamp = left.stat().st_size, left.stat().st_mtime_ns
    entered, resume = threading.Event(), threading.Event()
    equal = native_read._sheet_equal

    def pause_after_read(*args):
        result = equal(*args)
        if not entered.is_set():
            entered.set()
            assert resume.wait(10)
        return result

    monkeypatch.setattr(native_read, "_sheet_equal", pause_after_read)
    with ThreadPoolExecutor(1) as pool:
        first = pool.submit(folder_compare.content_equal, str(left), right)
        try:
            assert entered.wait(5)
            book(left, {"S": after})
            assert (left.stat().st_size, left.stat().st_mtime_ns) == (size, stamp)
            assert not loaders._values_cache
            assert folder_compare.content_equal(str(left), right) == (after == 1)
        finally:
            resume.set()
        assert first.result(5) == (before == 1)
