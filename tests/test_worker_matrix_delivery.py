import threading

import pytest

from excelmerge.diff3_view import Diff3View
from excelmerge.diff_view import DiffView
from excelmerge.loaders import clear_values_cache, load_values_any
from excelmerge.statusbar import StatusBar


@pytest.fixture
def paths(tmp_path):
    paths = []
    for value in ("left", "base", "right"):
        path = tmp_path / (value + ".csv")
        path.write_text("ID,V\n1," + value + "\n2\n", encoding="utf-8")
        paths.append(str(path))
    return paths


def start_load(view, kind, paths):
    left, base, right = paths
    if kind == "triple":
        view._session_paths = tuple(paths)
        view._template = base
    else:
        view.panel_a.set_path(left)
        if kind == "preview":
            view._run_preview("a", left)
            return view._preview_workers["a"]
        view.panel_b.set_path(right)
    view._run_compare()
    return view._load_worker


@pytest.mark.parametrize("kind", ["preview", "pair", "same-file", "triple"])
def test_loaded_views_and_cached_rows(qapp, paths, kind):
    view = (Diff3View if kind == "triple" else DiffView)(StatusBar())
    if kind == "same-file":
        paths[2] = paths[0]
    try:
        worker = start_load(view, kind, paths)
        assert worker.wait(5000)
        qapp.processEvents()
        if kind != "preview":
            assert view._diff_worker.wait(5000)
            qapp.processEvents()
        left = load_values_any(paths[0])
        if kind == "preview":
            assert view._preview_data["a"] is left
            model = view.panel_a.table._model
            assert [[model.display_text(r, c) for c in range(model.data_cols)]
                    for r in range(model.data_rows)] == left
        elif kind == "pair":
            assert view._raw_data["a"] is left
            expected = [[("same", v, v) for v in row] for row in left]
            expected[1][1] = ("modified", "left", "right")
            assert view._diff_matrix == expected
            assert view._diff_row_meta == [(0, 0), (1, 1), (2, 2)]
            view._set_matrix_cell(1, 1, ("same", "left", "left"))
            assert view._diff_matrix[1][1][2] == "left"
            assert load_values_any(paths[2])[1][1] == "right"
        elif kind == "same-file":
            assert view._raw_data["a"] is view._raw_data["b"] is left
            view._set_matrix_cell(1, 1, ("modified", "left", "edited"))
            assert view._raw_data["b"][1][1] == "left"
        else:
            assert view._raw[0] is left
            expected = [[("same", v, v, v) for v in row] for row in left]
            expected[1][1] = ("conflict", "left", "base", "right")
            assert view._matrix == expected
            assert view._row_meta == [(0, 0, 0), (1, 1, 1), (2, 2, 2)]
        assert load_values_any(paths[0]) is left
        assert left == [["ID", "V"], ["1", "left"], ["2", ""]]
    finally:
        view.shutdown()
        view.deleteLater()


@pytest.mark.parametrize("kind", ["preview", "pair", "triple"])
def test_queued_result_superseded_then_cancelled(qapp, monkeypatch, paths, kind):
    view = (Diff3View if kind == "triple" else DiffView)(StatusBar())
    seen = []
    receiver = "_on_preview_done" if kind == "preview" else "_on_loaded"
    monkeypatch.setattr(view, receiver, lambda *args: seen.append(args))
    try:
        old = start_load(view, kind, paths)
        assert old.wait(5000)
        clear_values_cache()
        current = start_load(view, kind, paths)
        assert current.wait(5000)
        cached = load_values_any(paths[0])
        clear_values_cache()
        qapp.processEvents()
        assert len(seen) == 1
        assert seen[0][int(kind == "preview")] is cached
        cancelled = start_load(view, kind, paths)
        assert cancelled.wait(5000)
        view.shutdown()
        qapp.processEvents()
        assert len(seen) == 1
    finally:
        view.shutdown()
        view.deleteLater()


@pytest.mark.parametrize("kind", ["preview", "pair", "triple"])
def test_slow_superseded_load_finishes_last(qapp, monkeypatch, paths, kind):
    from excelmerge import diff3_workers, workers

    entered = threading.Event()
    resume = threading.Event()
    view = (Diff3View if kind == "triple" else DiffView)(StatusBar())
    received = []
    receiver = "_on_preview_done" if kind == "preview" else "_on_loaded"
    monkeypatch.setattr(view, receiver, lambda *args: received.append(args))

    def delayed(path, *args, **kwargs):
        if path == paths[0] and not entered.is_set():
            entered.set()
            assert resume.wait(10)
        return load_values_any(path, *args, **kwargs)

    monkeypatch.setattr(diff3_workers if kind == "triple" else workers, "load_values_any", delayed)
    try:
        old = start_load(view, kind, paths)
        assert entered.wait(5)
        current = start_load(view, kind, paths)
        assert current.wait(5000)
        qapp.processEvents()
        assert len(received) == 1
        resume.set()
        assert old.wait(5000)
        qapp.processEvents()
        assert len(received) == 1
    finally:
        resume.set()
        view.shutdown()
        view.deleteLater()
