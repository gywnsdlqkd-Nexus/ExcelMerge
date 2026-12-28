# -*- coding: utf-8 -*-
"""여러 열 키의 틀 고정 범위와, 고정 열이 화면보다 넓을 때의 처리.

고정 띠가 본체 폭을 다 차지하면 예전에는 띠도 본체도 그리지 않아 표가 빈 화면이 되고
머리글도 없어 키를 되돌릴 수 없었다. 이제는 열을 고정하지 않고 가로로 스크롤하며,
창이 넓어지면 다시 고정한다. 함께 스크롤하는 표들은 늘 같은 열 수를 고정해야 한다 —
스크롤 값이 곧 열 번호라, 다르면 같은 값이 표마다 다른 열을 가리킨다.
"""
import os
import sys
import time

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import pytest
from PyQt5.QtCore import Qt
from freeze_support import wait_diff

NC, NR = 40, 60


def _rows():
    return [[f"H{c}" for c in range(NC)]] + [[f"value {r}_{c}" for c in range(NC)] for r in range(NR)]


def _settle(qapp, ms=120):
    end = time.time() + ms / 1000
    while time.time() < end:
        qapp.processEvents()


@pytest.fixture
def two(qapp):
    from excelmerge.main_window import MainWindow
    win = MainWindow()
    win.resize(1400, 800)
    win.show()
    view = win.tabs.currentWidget()
    view.panel_a.set_path("a.xlsx"); view.panel_b.set_path("b.xlsx")
    a = _rows()
    b = [r[:] for r in a]
    b[5][30] = "CH"
    view._on_loaded(a, b)
    wait_diff(win)
    _settle(qapp)
    view.win = win
    yield view
    win.close(); win.deleteLater(); qapp.processEvents()


@pytest.fixture
def three(qapp, tmp_path):
    import openpyxl
    from excelmerge.main_window import MainWindow
    paths = []
    for n, name in enumerate(("left", "base", "right")):
        rows = _rows()
        if n != 1:
            rows[5 + n][30] = f"CH{n}"
        wb = openpyxl.Workbook()
        for r in rows:
            wb.active.append(r)
        paths.append(str(tmp_path / f"{name}.xlsx"))
        wb.save(paths[-1])
    win = MainWindow()
    win.resize(1800, 800)
    win.show()
    view = win.open_merge3(*paths, "")
    end = time.time() + 20
    while not (view._matrix and view.status.currentMessage().startswith("비교 완료")):
        assert time.time() < end, view.status.currentMessage()
        qapp.processEvents()
    _settle(qapp)
    view.win = win
    yield view
    win.close(); win.deleteLater(); qapp.processEvents()


def _fcs(view):
    return list(view._freeze.values())


def _set_keys(view, cols):
    """표가 묶은 키를 들고 있는 상태를 만든다(표 상태만 — 비교는 다시 하지 않는다)."""
    for fc in _fcs(view):
        fc.host.set_key_cols(cols)
    view._refresh_freeze()


def _set_key(view, col):
    for fc in _fcs(view):
        fc.host.set_key_col(col)
    view._refresh_freeze()


def _state(view):
    """모든 표가 같은지 보고 (고정 열 수, 본체의 첫 열, 스크롤 값)을 돌려준다."""
    got = [(fc._n_cols, fc.host.columnAt(0), fc.host.horizontalScrollBar().value())
           for fc in _fcs(view)]
    assert len(set(got)) == 1, f"표마다 다르다: {got}"
    return got[0]


def _assert_drawn(view):
    for fc in _fcs(view):
        t = fc.host
        assert fc.corner.isVisible() and fc.top.isVisible(), "키 행과 머리글이 보이지 않는다"
        assert t.viewport().width() >= 60, f"본체가 비었다: {t.viewport().width()}px"
        assert t.horizontalHeader().width() == t.viewport().width()
        if fc._n_cols:
            assert fc.left.isVisible()
            assert fc.left.width() + t.verticalHeader().width() < t.width()
            assert fc._fw == sum(fc.corner.columnWidth(c) for c in range(fc._n_cols))
        else:
            assert not fc.left.isVisible() and fc._fw == 0
            assert not any(t.isColumnHidden(c) for c in range(NC)), "고정하지 않은 열이 숨겨졌다"


@pytest.fixture
def refreshes(monkeypatch):
    from excelmerge.widgets import FreezeController
    calls, real = [], FreezeController.refresh

    def spy(self, *a):
        calls.append(self)
        return real(self, *a)
    monkeypatch.setattr(FreezeController, "refresh", spy)
    return calls


# ── 고정 범위 ──────────────────────────────────────────────────────────────
@pytest.mark.parametrize("key,want", [
    ((0, 1), 2), ((0, 2), 1), ((0, 25), 1), ((2, 3), 4), ((4, 5), 6),
    ((1, 0), 2), ([0, 1, 2, 5], 3), ((3,), 4), ((), 0),
    (0, 1), (8, 9), (-1, 0), (None, 0),
])
def test_span_runs_to_the_first_key_and_its_neighbours(key, want):
    from excelmerge.widgets import FreezeController
    assert FreezeController.frozen_span(0, key, 10, 40) == (1, want)


def test_span_is_clamped_to_the_table():
    from excelmerge.widgets import FreezeController
    assert FreezeController.frozen_span(3, (1, 2, 3), 2, 3) == (2, 3)
    assert FreezeController.frozen_span(1, 9, 10, 4) == (2, 4)


def test_tables_freeze_by_all_key_columns(two, qapp):
    two.win.resize(2400, 800); _settle(qapp)
    for cols, want in (((0, 1), 2), ((0, 2), 1), ((2, 3), 4), ((), 0), ((1,), 2)):
        _set_keys(two, cols)
        assert _state(two)[0] == want, cols
        _assert_drawn(two)


# ── 고정 열이 화면보다 넓을 때 ─────────────────────────────────────────────
@pytest.mark.parametrize("cols", [(8,), (20, 21), tuple(range(12))])
def test_wide_keys_scroll_instead_of_leaving_a_blank_table(two, qapp, cols):
    _set_keys(two, cols)
    _assert_drawn(two)                       # 갱신 직후에도(이벤트를 돌리기 전)
    assert _state(two) == (0, 0, 0)
    _settle(qapp)
    _assert_drawn(two)
    assert _state(two) == (0, 0, 0)
    bar = two.panel_a.table.horizontalScrollBar()
    bar.setValue(bar.maximum()); _settle(qapp)
    assert two.panel_a.table.columnAt(two.panel_a.table.viewport().width() - 2) >= NC - 1


def test_freeze_returns_when_the_window_gets_wide_enough(two, qapp):
    _set_key(two, 4); _settle(qapp)
    assert _state(two)[0] == 0
    two.win.resize(2400, 800); _settle(qapp)
    assert _state(two) == (5, 5, 0)
    _assert_drawn(two)
    two.win.resize(1400, 800); _settle(qapp)
    assert _state(two)[0] == 0
    _assert_drawn(two)


def test_scrolled_place_is_kept_when_freezing_turns_off_and_on(two, qapp):
    """고정 여부가 바뀌면 같은 스크롤 값이 다른 열을 뜻한다 — 보던 열이 그대로 첫 열이어야 한다."""
    two.win.resize(2400, 800)
    _set_key(two, 4); _settle(qapp)
    two.panel_b.table.horizontalScrollBar().setValue(7); _settle(qapp)
    assert _state(two) == (5, 12, 7)
    two.win.resize(1400, 800); _settle(qapp)
    assert _state(two) == (0, 12, 12)
    two.win.resize(2400, 800); _settle(qapp)
    assert _state(two) == (5, 12, 7)


def test_single_key_freezes_exactly_where_it_was_drawn_before(two, qapp):
    """빈 화면이 되던 폭에서만 달라진다 — 80px 이상 남던 폭에서는 지금처럼 고정한다."""
    seen = set()
    _set_key(two, 4); _settle(qapp)
    t = two.panel_a.table
    band = sum(t.columnWidth(c) for c in range(5))
    around = band + t.verticalHeader().natural_size().width() + 2 * t.frameWidth() + 80
    for total in range(2 * around - 40, 2 * around + 120, 8):
        two.win.resize(total, 800); _settle(qapp, 30)
        left = [fc.host.width() - 2 * fc.host.frameWidth()
                - fc.host.verticalHeader().natural_size().width() - band for fc in _fcs(two)]
        was_drawn = min(left) >= 80
        seen.add(was_drawn)
        assert _state(two)[0] == (5 if was_drawn else 0), left
    assert seen == {True, False}, "전제: 경계의 양쪽을 모두 지나야 한다"


def test_both_tables_unfreeze_when_the_splitter_leaves_one_too_narrow(two, qapp):
    from PyQt5.QtWidgets import QSplitter
    two.win.resize(2800, 800)
    _set_key(two, 4); _settle(qapp)
    assert _state(two)[0] == 5
    split = next(s for s in two.findChildren(QSplitter) if s.isAncestorOf(two.panel_a.table)
                 and s.isAncestorOf(two.panel_b.table))
    for sizes in ([600, 2200], [2200, 600]):
        split.setSizes(sizes); _settle(qapp)
        assert abs(two.panel_a.table.width() - two.panel_b.table.width()) > 500, "전제: 폭이 다르다"
        assert _state(two)[0] == 0
        _assert_drawn(two)
        split.setSizes([1400, 1400]); _settle(qapp)
        assert _state(two)[0] == 5
        _assert_drawn(two)


def _split_all(view, qapp, sizes):
    from PyQt5.QtWidgets import QSplitter
    tables = [fc.host for fc in _fcs(view)]
    split = next(s for s in view.findChildren(QSplitter) if all(s.isAncestorOf(t) for t in tables))
    split.setSizes(sizes); _settle(qapp)
    return [t.width() for t in tables]


def _assert_folded(view, qapp, sizes, n):
    """접힌 표(폭 0)를 뺀 나머지는 고정이 그대로이고, 다시 펴면 모든 표의 고정 · 첫 열 · 스크롤 값이 같다."""
    widths = _split_all(view, qapp, sizes)
    assert [w == 0 for w in widths] == [s == 0 for s in sizes], "전제: 그 표만 접혔다"
    shown = [fc for fc, w in zip(_fcs(view), widths) if w]
    assert [fc._n_cols for fc in shown] == [n] * len(shown)
    for fc in shown:
        fc.host.horizontalScrollBar().setValue(7); _settle(qapp)
        assert not fc.host.viewport().isHidden() and fc.host.viewport().width() >= 80
    _split_all(view, qapp, [700] * len(sizes))
    assert _state(view)[0] == n
    _assert_drawn(view)


@pytest.mark.parametrize("sizes", [[1400, 0], [0, 1400]])
def test_folding_a_table_with_the_splitter_keeps_the_freeze(two, qapp, sizes):
    _set_key(two, 0); _settle(qapp)
    assert _state(two)[0] == 1
    _assert_folded(two, qapp, sizes, 1)


@pytest.mark.parametrize("sizes", [[1800, 1800, 0], [0, 1800, 1800], [0, 0, 1800]])
def test_folding_one_of_three_tables_keeps_the_freeze(three, qapp, sizes):
    _set_key(three, 0); _settle(qapp)
    assert _state(three)[0] == 1
    _assert_folded(three, qapp, sizes, 1)


def test_unfolding_lets_the_narrow_table_count_again(two, qapp):
    """접었을 때 넓어서 고정한 열이, 다시 펴면 들어가지 않는 폭 — 두 표가 함께 고정을 푼다."""
    _set_key(two, 7); _settle(qapp)
    assert _state(two)[0] == 0
    _split_all(two, qapp, [1400, 0])
    assert _fcs(two)[0]._n_cols == 8
    _split_all(two, qapp, [700, 700])
    assert _state(two)[0] == 0
    _assert_drawn(two)


# ── 열 폭을 끌 때 ──────────────────────────────────────────────────────────
def test_widening_a_frozen_column_until_nothing_is_left(two, qapp):
    _set_key(two, 1); _settle(qapp)
    assert _state(two)[0] == 2
    ch = two._freeze["a"].corner.horizontalHeader()
    ch.resizeSection(0, 900); _settle(qapp)
    assert _state(two)[0] == 0
    _assert_drawn(two)
    assert [fc.host.columnWidth(0) for fc in _fcs(two)] == [900, 900]


def test_narrowing_waits_for_the_mouse_and_then_freezes(two, qapp, monkeypatch):
    """끄는 도중 그 열을 숨기면 남은 이동이 숨은 폭으로만 남아 두 표의 폭이 갈라진다."""
    from PyQt5.QtWidgets import QApplication
    _set_key(two, 1); _settle(qapp)
    two._freeze["a"].corner.horizontalHeader().resizeSection(0, 900); _settle(qapp)
    held = [Qt.LeftButton]
    monkeypatch.setattr(QApplication, "mouseButtons", staticmethod(lambda: held[0]))
    hh = two.panel_a.table.horizontalHeader()
    for w in (700, 300, 200, 120):
        hh.resizeSection(0, w); _settle(qapp, 80)
        assert _state(two)[0] == 0, "끄는 중에 열이 사라졌다"
    held[0] = Qt.NoButton
    _settle(qapp, 200)
    assert _state(two)[0] == 2
    _assert_drawn(two)
    two._refresh_freeze(); _settle(qapp)
    assert [fc.corner.columnWidth(0) for fc in _fcs(two)] == [120, 120]


# ── 되풀이 · 비용 ──────────────────────────────────────────────────────────
def test_refresh_happens_once_per_change_and_never_repeats(two, qapp, refreshes):
    _set_key(two, 4); _settle(qapp)
    refreshes.clear()
    for total, crossing in ((1500, False), (1600, False), (2400, True), (2500, False), (1400, True)):
        two.win.resize(total, 800); _settle(qapp, 200)
        assert len(refreshes) == (len(_fcs(two)) if crossing else 0), total
        assert not any(fc._refit.isActive() for fc in _fcs(two))
        refreshes.clear()
    # 키를 바꾸면 표를 차례로 갱신한다 — 그사이의 어긋남 때문에 한 번 더 돌지 않는다.
    for key in (0, 8, 1):
        _set_key(two, key); _settle(qapp)
        assert len(refreshes) == len(_fcs(two)), key
        refreshes.clear()
    # 예약한 뒤 폭이 되돌아왔거나 다른 갱신이 먼저 맞췄으면 할 일이 없다.
    for fc in _fcs(two):
        fc._refit.start(0)
    _settle(qapp)
    assert refreshes == []


@pytest.mark.parametrize("key", [0, 8, -1])
def test_dragging_the_window_edge_does_not_refresh(two, qapp, refreshes, key):
    _set_key(two, key); _settle(qapp)
    refreshes.clear()
    for total in range(1450, 1750, 10):
        two.win.resize(total, 800); qapp.processEvents()
    _settle(qapp)
    assert refreshes == []


def test_closing_with_a_refit_pending_is_harmless(two, qapp):
    _set_key(two, 4); _settle(qapp)
    for fc in _fcs(two):
        fc._refit.start(0)
    two.win.resize(2400, 800)
    two.win.close()
    _settle(qapp)


def test_preview_is_left_alone(two, qapp):
    """비교 화면이 아니면 고정하지 않으므로 폭이 바뀌어도 할 일이 없다."""
    _set_key(two, 4); _settle(qapp)
    two._clear_freeze()
    two.win.resize(2400, 800); _settle(qapp)
    assert not any(fc.active or fc.corner.isVisible() or fc._refit.isActive() for fc in _fcs(two))


# ── 3파일 ──────────────────────────────────────────────────────────────────
def test_three_tables_agree(three, qapp):
    from PyQt5.QtWidgets import QSplitter
    _set_key(three, 0); _settle(qapp)
    assert _state(three)[0] == 1
    _set_key(three, 8); _settle(qapp)
    assert _state(three) == (0, 0, 0)
    _assert_drawn(three)
    _set_key(three, 3)
    three.win.resize(3000, 800); _settle(qapp)
    assert _state(three)[0] == 4
    _assert_drawn(three)
    tables = [fc.host for fc in _fcs(three)]
    split = next(s for s in three.findChildren(QSplitter) if all(s.isAncestorOf(t) for t in tables))
    split.setSizes([1300, 1300, 400]); _settle(qapp)
    assert max(t.width() for t in tables) - min(t.width() for t in tables) > 300, "전제: 폭이 다르다"
    assert _state(three)[0] == 0
    _assert_drawn(three)
    split.setSizes([1000, 1000, 1000]); _settle(qapp)
    assert _state(three)[0] == 4


if __name__ == "__main__":
    sys.exit(pytest.main([__file__, "-q"]))
