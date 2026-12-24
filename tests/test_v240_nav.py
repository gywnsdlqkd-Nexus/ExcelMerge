# -*- coding: utf-8 -*-
"""v240 변경 이동 — 이어 가는 위치, 정차할 곳, 머리글 행, 위치 표시, 메뉴 단축키, 변경 시트. 합성 데이터만 쓴다."""
import time

import openpyxl
import pytest
from PyQt5.QtCore import QItemSelection, QItemSelectionModel, Qt
from PyQt5.QtGui import QKeySequence
from PyQt5.QtTest import QTest
from PyQt5.QtWidgets import QApplication, QMenu, QMessageBox, QShortcut

from excelmerge.constants import DIR_A2B, DIR_B2A
from excelmerge.main_window import MainWindow


def _wait(pred, sec=30):
    end = time.time() + sec
    while time.time() < end:
        QApplication.processEvents()
        if pred():
            return True
        time.sleep(0.005)
    return False


def _book(path, sheets):
    if isinstance(sheets, list):
        sheets = {"Sheet": sheets}
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, rows in sheets.items():
        ws = wb.create_sheet(name)
        for r in rows:
            ws.append(r)
    wb.save(str(path))
    return str(path)


@pytest.fixture
def win(qapp, monkeypatch):
    for k in ("information", "warning", "critical"):
        monkeypatch.setattr(QMessageBox, k, staticmethod(lambda *a, **k: QMessageBox.Ok))
    monkeypatch.setattr(QMessageBox, "question", staticmethod(lambda *a, **k: QMessageBox.Yes))
    w = MainWindow()
    w.resize(1100, 600)
    w.show()
    yield w
    w.close()
    w.deleteLater()


def _done(v):
    return lambda: v.status.currentMessage().startswith("비교 완료")


def _open(win, tmp_path, a, b):
    v = win.open_file_compare(_book(tmp_path / "a.xlsx", a), _book(tmp_path / "b.xlsx", b))
    assert _wait(_done(v))
    return v


def _open3(win, tmp_path, left, base, right):
    v = win.open_merge3(*(_book(tmp_path / f"{n}.xlsx", s)
                          for n, s in (("l", left), ("m", base), ("r", right))), "")
    assert _wait(_done(v))
    return v


def _tables(v):
    return [p.table for p in v.panels.values()]


def _key(v, seq):
    """그 뷰에 등록된 단축키를 발동한다."""
    want = QKeySequence(seq)
    hits = [s for s in v.findChildren(QShortcut) if s.parent() is v and s.key() == want]
    assert len(hits) == 1, f"{seq} 단축키 {len(hits)}개"
    hits[0].activated.emit()
    QApplication.processEvents()
    return v.status.currentMessage()


def _at(v):
    """선택된 칸 하나 — 모든 패널이 같아야 한다."""
    cells = {frozenset(t.get_selected_cells()) for t in _tables(v)}
    assert len(cells) == 1, cells
    (cell,), = cells
    return cell


def _pick(table, cells):
    sel = QItemSelection()
    for r, c in cells:
        i = table.model().index(r, c)
        sel.select(i, i)
    table._move_current_cell(*cells[-1])
    table.selectionModel().select(sel, QItemSelectionModel.ClearAndSelect)


def _walk(v, seq="Alt+Down", limit=60):
    """끝에 닿을 때까지 이동하며 선 칸 목록."""
    out = []
    for _ in range(limit):
        msg = _key(v, seq)
        if "입니다" in msg.split("  | ")[0] or "없습니다" in msg.split("  | ")[0]:
            return out
        out.append(_at(v))
    raise AssertionError("끝나지 않음")


LAGER = ["Artikel", "Menge", "Preis", "Regal"]


def _lager(n=40):
    return [LAGER] + [[f"L-{i:03}", i, i * 1.5, f"R{i % 7}"] for i in range(1, n + 1)]


# ── 이어 가기 ───────────────────────────────────────────────────────────────

def _with_edits(rows, at):
    out = [list(r) for r in rows]
    for r, c in at:
        out[r][c] = f"neu {r}/{c}"
    return out


SPOTS = [(2, 1), (2, 3), (5, 1), (6, 2), (9, 3), (14, 1), (14, 2), (20, 1), (25, 3), (30, 2), (33, 1), (40, 3)]


def test_twelve_changes_take_two_keys_each(win, tmp_path):
    a = _lager()
    v = _open(win, tmp_path, a, _with_edits(a, SPOTS))
    keys = 0
    for _ in SPOTS:
        _key(v, "Alt+Down")
        QTest.keyClick(v.panel_a.table, Qt.Key_Right, Qt.AltModifier)
        keys += 2
        assert not v.panel_a.table.selectionModel().hasSelection(), "준비 색이 보이게 선택은 지운다"
    assert v._staged == {s: DIR_A2B for s in SPOTS} and keys == 24


def test_twelve_changes_take_two_keys_each_with_three_files(win, tmp_path):
    base = _lager()
    v = _open3(win, tmp_path, _with_edits(base, SPOTS), base, base)
    for _ in SPOTS:
        _key(v, "Alt+Down")
        QTest.keyClick(v.panel_b.table, Qt.Key_Right, Qt.AltModifier)
    assert set(v._staged) == set(SPOTS)


@pytest.mark.parametrize("three", [False, True])
def test_cancel_undo_and_exclusion_keep_the_place(win, tmp_path, three):
    a = _lager()
    b = _with_edits(a, SPOTS)
    v = _open3(win, tmp_path, b, a, a) if three else _open(win, tmp_path, a, b)
    t = _tables(v)[0]
    for _ in range(4):
        _key(v, "Alt+Down")
    QTest.keyClick(t, Qt.Key_Right, Qt.AltModifier)
    _key(v, "Ctrl+Z")
    _key(v, "Alt+Down")
    assert _at(v) == SPOTS[4], "실행 취소 뒤 처음으로 돌아갔다"
    QTest.keyClick(t, Qt.Key_Right, Qt.AltModifier)
    _key(v, "Alt+Up")
    _key(v, "Alt+Down")
    assert _at(v) == SPOTS[4]
    QTest.keyClick(t, Qt.Key_Backspace, Qt.AltModifier)
    _key(v, "Alt+Up")
    assert _at(v) == SPOTS[3], "병합 준비를 취소하면 그 자리에서 이어 간다"
    t.columns_exclude_set.emit([1], True)
    assert _key(v, "Alt+Down").startswith("변경 3/7")
    assert _at(v) == (9, 3)


def test_the_place_is_forgotten_with_a_new_key_or_comparison(win, tmp_path):
    a = _lager()
    v = _open(win, tmp_path, a, _with_edits(a, SPOTS))
    for again in (lambda: v._on_key_col_changed(-1), v._run_refresh):
        for _ in range(3):
            _key(v, "Alt+Down")
        QTest.keyClick(v.panel_a.table, Qt.Key_Right, Qt.AltModifier)
        v.status.clearMessage()
        again()
        assert _wait(lambda: v._shown_token == v._diff_token
                     and v.status.currentMessage().startswith(("비교 완료", "키: ")))
        _key(v, "Alt+Down")
        assert _at(v) == SPOTS[0]


def test_the_place_follows_the_row_after_a_save(win, tmp_path):
    """앞쪽의 행을 지우는 저장이면 화면의 행 번호가 당겨진다 — 번호가 아니라 그 행에서 이어 간다."""
    a = _lager()
    b = _with_edits(a, [(10, 1), (20, 2), (30, 3)])
    b[4:4] = [[f"X-{i}", 0, 0, "alt"] for i in range(5)]          # B 에만 있는 행 5개(5~9행)
    v = _open(win, tmp_path, a, b)
    extra = [r for r, m in enumerate(v._diff_row_meta) if m[0] is None]
    _pick(v.panel_a.table, [(r, 0) for r in extra])
    v._stage_selected(DIR_A2B)                                   # B 에서 지운다
    at = next(r for r, row in enumerate(v._diff_matrix) if row[0][1] == "L-020")
    _pick(v.panel_a.table, [(at, 2)])
    v._stage_selected(DIR_A2B)
    v.status.clearMessage()
    v._save_staged("b")
    assert _wait(_done(v))
    assert _key(v, "Alt+Down").startswith("변경 2/2"), v.status.currentMessage()
    assert v._diff_matrix[_at(v)[0]][0][1] == "L-030"


def test_a_deleted_row_hands_the_place_to_the_row_before_it(win, tmp_path):
    a = _lager()
    b = _with_edits(a, [(5, 1), (30, 3)])
    b.insert(20, ["X-1", 0, 0, "alt"])
    v = _open(win, tmp_path, a, b)
    _key(v, "Alt+Down")
    _key(v, "Alt+Down")
    QTest.keyClick(v.panel_a.table, Qt.Key_Right, Qt.AltModifier)
    v.status.clearMessage()
    v._save_staged("b")
    assert _wait(_done(v))
    _key(v, "Alt+Down")
    assert v._diff_matrix[_at(v)[0]][0][1] == "L-030"


def test_saving_three_files_keeps_the_place(win, tmp_path):
    base = _lager()
    v = _open3(win, tmp_path, _with_edits(base, SPOTS), base, base)
    for _ in range(3):
        _key(v, "Alt+Down")
    QTest.keyClick(v.panel_b.table, Qt.Key_Right, Qt.AltModifier)
    v._save("b")
    assert _wait(lambda: v.status.currentMessage().startswith("저장 완료"))
    _key(v, "Alt+Down")
    assert _at(v) == SPOTS[3]


def test_a_sheet_with_prepared_cells_keeps_its_place(win, tmp_path):
    a = _lager()
    v = _open(win, tmp_path, {"Januar": a, "Februar": a},
              {"Januar": _with_edits(a, SPOTS), "Februar": _with_edits(a, [(3, 1)])})
    for _ in range(4):
        _key(v, "Alt+Down")
    QTest.keyClick(v.panel_a.table, Qt.Key_Right, Qt.AltModifier)
    for i, first in ((1, (3, 1)), (0, SPOTS[4])):
        v.status.clearMessage()
        v.sheet_tabs.setCurrentIndex(i)
        assert _wait(_done(v))
        _key(v, "Alt+Down")
        assert _at(v) == first


def test_the_place_is_the_clicked_panel(win, tmp_path):
    """선택은 두 패널이 맞춰지지만 현재 셀은 누른 패널만 바뀐다 — 방금 누른 칸에서 이어 간다."""
    a = _lager()
    v = _open(win, tmp_path, a, _with_edits(a, SPOTS))
    _key(v, "Alt+Down")
    t = v.panel_b.table
    t.selectionModel().setCurrentIndex(t.model().index(20, 2), QItemSelectionModel.ClearAndSelect)
    _key(v, "Alt+Down")
    assert _at(v) == (25, 3)


def test_the_place_is_the_last_cell_of_a_selection_in_the_other_panel(win, tmp_path):
    """B 패널에서 여러 칸을 고르면 A 의 옛 현재 셀도 선택 안에 든다 — 포커스가 있는 표의 칸에서 이어 간다."""
    a = _lager()
    v = _open(win, tmp_path, a, _with_edits(a, SPOTS))
    _key(v, "Alt+Down")
    t = v.panel_b.table
    t.setFocus()
    sel = QItemSelection(t.model().index(2, 1), t.model().index(9, 3))
    t.selectionModel().setCurrentIndex(t.model().index(9, 3), QItemSelectionModel.NoUpdate)
    t.selectionModel().select(sel, QItemSelectionModel.ClearAndSelect)
    QTest.keyClick(t, Qt.Key_Right, Qt.AltModifier)
    assert len(v._staged) == 5
    _key(v, "Alt+Down")
    assert _at(v) == SPOTS[5], "준비한 범위 안으로 되돌아갔다"


def test_a_place_noted_while_comparing_again_is_forgotten(win, tmp_path):
    """키를 바꿔 다시 비교하는 동안에도 옛 표의 열은 제외할 수 있다 — 그때 기억한 자리는 새 표의 칸이 아니다."""
    a = _lager()
    v = _open(win, tmp_path, a, _with_edits(a, SPOTS))
    for _ in range(5):
        _key(v, "Alt+Down")
    v._on_key_col_changed(-1)
    v.panel_a.table.columns_exclude_set.emit([3], True)
    assert _wait(lambda: v._shown_token == v._diff_token)
    assert _key(v, "Alt+Down").startswith("변경 1/") and _at(v) == SPOTS[0]


# ── 비교 직후 ───────────────────────────────────────────────────────────────

@pytest.mark.parametrize("three", [False, True])
def test_the_first_step_after_comparing_is_the_first_change(win, tmp_path, three):
    """보이는 첫 칸이 바뀐 칸이어도 건너뛰지 않는다 — 비교 직후에는 현재 셀이 없다."""
    a = [["código", "plato", "precio"], ["p1", "Paella", 12], ["p2", "Gazpacho", 7], ["p3", "Flan", 4]]
    b = _with_edits(a, [(1, 1), (3, 2)])
    v = _open3(win, tmp_path, b, a, a) if three else _open(win, tmp_path, a, b)
    t = _tables(v)[1 if three else 0]
    assert QApplication.focusWidget() is t
    assert all(not x.currentIndex().isValid() for x in _tables(v)), "고르지 않은 칸이 현재 셀로 보인다"
    assert t.verticalScrollBar().value() == t.verticalScrollBar().minimum()
    v.find_edit.setFocus()
    t.setFocus()                                         # 포커스가 다시 들어와도 같다
    assert not t.currentIndex().isValid()
    assert _key(v, "Alt+Down").startswith("변경 1/2") and _at(v) == (1, 1)


@pytest.mark.parametrize("three", [False, True])
def test_no_selected_cell_means_an_empty_value_box(win, tmp_path, three):
    """새로고침 · 시트 전환 · 키 변경 · 열 제외 뒤에는 고른 셀이 없다 — 앞 표의 값이 셀값란에 남지 않는다."""
    a = {"Enero": _lager(), "Febrero": _lager()}
    b = {n: _with_edits(r, SPOTS) for n, r in a.items()}
    v = _open3(win, tmp_path, b, a, a) if three else _open(win, tmp_path, a, b)
    t = _tables(v)[0]
    for act in (v._run_refresh, lambda: v.sheet_tabs.setCurrentIndex(1), lambda: v._on_key_col_changed(-1),
                lambda: t.columns_exclude_set.emit([3], True)):
        _key(v, "Alt+Down")
        assert all(p.cell_edit.toPlainText() for p in v.panels.values())
        v.status.clearMessage()
        act()
        assert _wait(lambda: v.status.currentMessage().startswith(("비교 완료", "키: ", "비교 제외 열")))
        assert not any(x.selectionModel().hasSelection() for x in _tables(v))
        assert [p.cell_edit.toPlainText() for p in v.panels.values()] == [""] * len(v.panels)


def test_arrow_keys_start_at_a_visible_cell(win, tmp_path):
    a = _lager()
    v = _open(win, tmp_path, a, _with_edits(a, SPOTS))
    QTest.keyClick(v.panel_a.table, Qt.Key_Down)
    r, c = _at(v)
    assert not v.panel_a.table.isRowHidden(r) and v.panel_a.cell_edit.isEnabled()


# ── 머리글 행 ───────────────────────────────────────────────────────────────

@pytest.mark.parametrize("three", [False, True])
def test_a_change_in_a_frozen_row_is_a_stop_and_can_be_found(win, tmp_path, three):
    """2파일은 머리글 이름, 3파일은 머리글 위의 제목 행(3파일은 이름이 다른 열을 두 열로 나눈다)."""
    a = [["Patient", "Alter", "Station"]] + [[f"P{i}", 30 + i, "Ost"] for i in range(80)]
    if three:
        a.insert(0, ["Bericht", "", "Station"])
    b = _with_edits(a, [(0, 2)])
    v = _open3(win, tmp_path, b, a, a) if three else _open(win, tmp_path, a, b)
    if three:
        v.status.clearMessage()
        v._on_key_row_changed(1)
        assert _wait(_done(v))
    v.diff_only_btn.setChecked(False)
    t = _tables(v)[1 if three else 0]
    t.verticalScrollBar().setValue(30)
    assert _key(v, "Alt+Down").startswith("변경 1/1")
    assert _at(v) == (0, 2) and t.verticalScrollBar().value() == 30, "보이는 머리글로 가며 본체를 스크롤했다"
    assert [p.cell_edit.toPlainText() for p in v.panels.values()] == (
        ["neu 0/2", "Station", "Station"] if three else ["Station", "neu 0/2"])
    QTest.keyClick(t, Qt.Key_Right, Qt.AltModifier)
    assert set(v._staged) == {(0, 2)}
    v.find_edit.setText("neu 0" if three else "station")
    v._goto_find(+1)
    assert _at(v) == (0, 2) and "1/1" in v.status.currentMessage()


def test_only_the_header_changed_with_the_filter_on(win, tmp_path):
    """바뀐 행만 보면 본체가 비어도 머리글의 변경으로 간다."""
    a = _lager(5)
    v = _open(win, tmp_path, a, _with_edits(a, [(0, 1)]))
    assert "수정된 셀 1개" in v.status.currentMessage()
    assert _key(v, "Alt+Down").startswith("변경 1/1")


@pytest.mark.parametrize("filtered", [True, False])
def test_a_header_far_to_the_right_is_scrolled_into_view(win, tmp_path, filtered):
    a = [[f"Metric {c:02}" for c in range(60)]] + [[f"{r}-{c}" for c in range(60)] for r in range(30)]
    v = _open(win, tmp_path, a, _with_edits(a, [(0, 50)]))
    v.diff_only_btn.setChecked(filtered)
    _key(v, "Alt+Down")
    for t in _tables(v):
        x = t.columnViewportPosition(50)
        assert 0 <= x and x + t.columnWidth(50) <= t.viewport().width()


def test_rows_above_the_key_row_are_stops_too(win, tmp_path):
    a = [["Bericht 2024", ""], ["", ""], ["Konto", "Saldo"], ["K1", 5], ["K2", 6]]
    b = _with_edits(a, [(0, 0), (2, 1), (4, 1)])
    v = _open(win, tmp_path, a, b)
    v.status.clearMessage()
    v._on_key_row_changed(2)
    assert _wait(lambda: v.status.currentMessage().startswith("키: "))
    assert _walk(v) == [(0, 0), (2, 1), (4, 1)]
    assert _walk(v, "Alt+Up") == [(2, 1), (0, 0)]


# ── 한쪽에만 있는 행 · 열 ────────────────────────────────────────────────────

def test_a_row_on_one_side_is_one_stop(win, tmp_path):
    a = _lager(12)
    b = _with_edits(a, [(3, 1), (9, 2)])
    b.insert(6, ["N-1", 1, 2, "neu"])                    # B 에만
    del b[-1]                                            # A 에만
    v = _open(win, tmp_path, a, b)
    assert _walk(v) == [(3, 1), (6, 0), (10, 2), (13, 0)]
    assert _walk(v, "Alt+Up") == [(10, 2), (6, 0), (3, 1)]
    assert v._count_changed() == 2 + 4 + 4               # 상태바의 변경된 셀 수는 그대로 칸 수


def test_a_column_on_one_side_is_one_stop(win, tmp_path):
    a = _lager(20)
    b = [[*r[:2], ("Farbe" if i == 0 else f"f{i}"), *r[2:]] for i, r in enumerate(a)]
    b[7][1] = 999
    v = _open(win, tmp_path, a, b)
    assert _walk(v) == [(0, 2), (7, 1)]
    v.panel_a.table.columns_exclude_set.emit([2], True)
    assert v._change_stops() == [(7, 1)]


def test_a_wider_file_compared_by_position(win, tmp_path):
    """머리글이 겹쳐 위치로 맞춘 표 — 더 넓은 쪽의 열도 열마다 한 번이다."""
    a = [["Tag", "Tag"]] + [[f"t{i}", i] for i in range(15)]
    b = [["Tag", "Tag", "Tag"]] + [[f"t{i}", i, f"z{i}"] for i in range(15)]
    v = _open(win, tmp_path, a, b)
    assert len(v._change_stops()) == 1, v._change_stops()


def test_row_and_column_stops_with_three_files(win, tmp_path):
    base = _lager(12)
    left = _with_edits(base, [(3, 1)])
    del left[8]                                          # 왼쪽이 지운 행(오른쪽은 그대로)
    right = [[*r, "Notiz" if i == 0 else f"n{i}"] for i, r in enumerate(base)]
    right.append(["R-1", 5, 5, "R9", "neu"])             # 오른쪽의 새 행
    v = _open3(win, tmp_path, left, base, right)
    assert _walk(v) == [(0, 4), (3, 1), (8, 0), (13, 0)]


def test_conflict_steps_visit_every_open_cell(win, tmp_path):
    """한쪽이 지우고 다른 쪽이 고친 행 · 양쪽이 만든 행의 충돌은 칸마다 고른다."""
    base = _lager(8)
    left = _with_edits(base, [(2, 1)]) + [["Z-1", 1, 2, "links"]]
    right = [list(r) for r in base] + [["Z-1", 1, 3, "rechts"]]
    right[2][1] = "anders"
    del left[5]
    right[5][1] = "geändert"
    v = _open3(win, tmp_path, left, base, right)
    n = v._count_conflicts(v._keep_mask())[1]
    assert n > 4 and _key(v, "Alt+Shift+Down") == f"미해결 충돌 1/{n}"
    assert _walk(v, "Alt+Shift+Down") and len(v._open_conflicts()) == n
    assert v.status.currentMessage() == "마지막 미해결 충돌입니다."
    stops = v._change_stops()
    assert (2, 1) in stops and sum(r == 5 for r, _c in stops) == 1
    new = [c for r, c in stops if r == len(v._matrix) - 1]
    assert new == [0, 2, 3], "양쪽이 만든 새 행 — 행 한 번과 다르게 쓴 칸"
    _pick(v.panel_b.table, [(2, 1)])
    QTest.keyClick(v.panel_b.table, Qt.Key_Left, Qt.AltModifier)
    assert _key(v, "Alt+Shift+Down") == f"미해결 충돌 1/{n - 1}", "고른 충돌은 목록에서 빠진다"
    v._undo_last()
    assert len(v._open_conflicts()) == n


# ── 위치 표시 ───────────────────────────────────────────────────────────────

def test_the_position_matches_the_stops(win, tmp_path):
    a = _lager()
    v = _open(win, tmp_path, a, _with_edits(a, SPOTS))
    for i in range(len(SPOTS)):
        assert _key(v, "Alt+Down") == f"변경 {i + 1}/12"
    assert _key(v, "Alt+Down") == "마지막 변경 셀입니다."
    assert _key(v, "Alt+Up") == "변경 11/12"
    for _ in range(10):
        _key(v, "Alt+Up")
    assert _key(v, "Alt+Up") == "첫 변경 셀입니다."
    v.diff_only_btn.setChecked(False)
    assert _key(v, "Alt+Down") == "변경 2/12"
    v.panel_a.table.columns_exclude_set.emit([0, 1, 2, 3], True)       # 키 열은 제외되지 않는다
    assert _key(v, "Alt+Down") == "변경된 셀이 없습니다." and v._count_changed() == 0


def test_a_hundred_thousand_changes_stay_instant(win, tmp_path):
    from excelmerge.diff_engine import row_change_masks
    v = _open(win, tmp_path, _lager(3), _lager(3))
    head = [("same", f"c{c}", f"c{c}") for c in range(50)]
    v._diff_matrix = [head] + [[("modified", "x", "y")] * 50 for _ in range(2000)]
    v._diff_row_meta = [(r, r) for r in range(2001)]
    v._diff_col_meta = [(c, c) for c in range(50)]
    v._row_masks = row_change_masks(v._diff_matrix)
    v._refresh_tables()
    v._goto_changed(+1)
    times = []
    for _ in range(5):
        t0 = time.perf_counter()
        v._goto_changed(+1)
        times.append(time.perf_counter() - t0)
    assert v.status.currentMessage() == "변경 6/100000"
    assert min(times) < 0.05, times


# ── 메뉴의 단축키 ────────────────────────────────────────────────────────────

@pytest.fixture
def menus(monkeypatch):
    seen = []

    def grab(menu, *a):
        seen.append([x.text() for x in menu.actions() if x.text()])
        assert all(x.shortcut().isEmpty() for x in menu.actions()), "QAction 단축키로 등록하면 키를 다툰다"
    monkeypatch.setattr(QMenu, "popup", grab)
    monkeypatch.setattr(QMenu, "exec_", grab)
    return seen


def _keys(texts):
    return [x.split("\t")[1] if "\t" in x else "" for x in texts if "병합 준비" in x]


def test_menus_show_the_merge_keys(win, tmp_path, menus):
    a = _lager()
    v = _open(win, tmp_path, a, _with_edits(a, SPOTS))
    t = v.panel_a.table
    for spot in ((2, 1), (6, 2)):
        _pick(t, [spot])
        v._stage_selected(DIR_B2A)
    _pick(t, [(2, 1), (2, 3)])                           # 준비한 칸과 아직인 칸
    t._popup_cell_menu(t.mapToGlobal(t.rect().center()))
    assert _keys(menus[-1]) == ["Alt+→", "Alt+←", "Alt+Backspace"]
    # 머리글 — 단축키는 선택에 작용하므로, 누른 열 · 행이 선택돼 있을 때만 적는다
    h = t.horizontalHeader()
    from PyQt5.QtCore import QPoint
    at_col = QPoint(h.sectionViewportPosition(1) + 5, 5)
    at_row = QPoint(5, t.verticalHeader().sectionViewportPosition(2) + 5)
    for select, show, at in ((lambda: t._select_cols([1]), t._show_header_context_menu, at_col),
                             (lambda: t._select_rows([2]), t._show_row_header_context_menu, at_row)):
        _pick(t, [(21, 3)])
        show(at)
        assert _keys(menus[-1]) == ["", "", ""], menus[-1]
        select()
        show(at)
        assert _keys(menus[-1]) == ["Alt+→", "Alt+←", "Alt+Backspace"], menus[-1]
    f = v._freeze["a"]
    t._select_cols([0])
    ch = f.corner.horizontalHeader()
    f._corner_col_menu(QPoint(ch.sectionViewportPosition(0) + 5, 5))
    assert menus[-1]


def test_three_file_menu_and_tooltips(win, tmp_path, menus):
    base = _lager()
    v = _open3(win, tmp_path, _with_edits(base, SPOTS), base, base)
    t = v.panel_b.table
    _pick(t, [SPOTS[0]])
    t._popup_cell_menu(t.mapToGlobal(t.rect().center()))
    assert _keys(menus[-1]) == ["Alt+→", "Alt+←", "", "", "", ""], "키가 없는 방향에는 적지 않는다"
    assert "Alt+Shift+↑" in v.prev_diff_btn.toolTip() and "Alt+Shift+↓" in v.next_diff_btn.toolTip()


# ── 변경 시트 ───────────────────────────────────────────────────────────────

MONTHS = ["Jan", "Feb", "Mar", "Apr"]


def _months(changed):
    a = _lager(10)
    return ({m: a for m in MONTHS},
            {m: _with_edits(a, changed.get(m, [])) for m in MONTHS})


@pytest.mark.parametrize("three", [False, True])
def test_moving_between_changed_sheets(win, tmp_path, three):
    a, b = _months({"Jan": [(2, 1)], "Mar": [(4, 1), (5, 2)], "Apr": [(1, 1)]})
    v = _open3(win, tmp_path, b, a, a) if three else _open(win, tmp_path, a, b)
    assert _wait(lambda: v._sheet_check == "done")
    assert _key(v, "Alt+Down") == "변경 1/1  | 다음 변경 시트: Mar (Alt+PgDn)"
    last = "마지막 변경 셀입니다."               # 2파일과 3파일이 같은 말을 쓴다
    assert _key(v, "Alt+Down") == f"{last}  | 다음 변경 시트: Mar (Alt+PgDn)"
    v.status.clearMessage()
    _key(v, "Alt+PgDown")
    assert v._current_sheet == "Mar" and _wait(_done(v))
    assert _key(v, "Alt+Down") == "변경 1/2"
    assert _key(v, "Alt+PgUp") and v._current_sheet == "Jan" and _wait(_done(v))
    assert _key(v, "Alt+PgUp") == "이전 변경 시트가 없습니다."
    v.status.clearMessage()
    v.sheet_tabs.setCurrentIndex(3)
    assert _wait(_done(v))
    assert _key(v, "Alt+Down") == "변경 1/1"
    assert _key(v, "Alt+PgDown") == "다음 변경 시트가 없습니다."


def test_says_so_while_the_sheets_are_still_checked(win, tmp_path, monkeypatch):
    from excelmerge import diff_view
    monkeypatch.setattr(diff_view.SheetDiffWorker, "run", lambda self: None)       # 끝나지 않는 판정
    a, b = _months({"Jan": [(2, 1)], "Mar": [(4, 1)]})
    v = _open(win, tmp_path, a, b)
    assert "확인하는 중" in _key(v, "Alt+Down")
    assert "확인하는 중" in _key(v, "Alt+PgDown") and v._current_sheet == "Jan"


def test_a_failed_sheet_check_is_not_reported_as_running(win, tmp_path, monkeypatch):
    from excelmerge import diff_view
    monkeypatch.setattr(diff_view.SheetDiffWorker, "run", lambda self: self.error.emit("x"))
    a, b = _months({"Jan": [(2, 1)]})
    v = _open(win, tmp_path, a, b)
    assert _wait(lambda: v._sheet_check == "failed")
    assert _key(v, "Alt+Down") == "변경 1/1"
    assert "확인하지 못했습니다" in _key(v, "Alt+PgDown")


def test_a_single_sheet_says_nothing_about_sheets(win, tmp_path):
    a = _lager(5)
    v = _open(win, tmp_path, a, _with_edits(a, [(2, 1)]))
    assert _key(v, "Alt+Down") == "변경 1/1"


@pytest.mark.parametrize("three", [False, True])
def test_tab_tooltips_count_only_what_was_compared(win, tmp_path, three):
    """열어 본 시트의 수는 상태바와 같고, 열지 않은 시트에는 수를 적지 않는다. 탭 글자는 시트 이름 그대로."""
    a, b = _months({"Jan": [(2, 1), (2, 2)], "Mar": [(4, 1), (5, 2)]})
    v = _open3(win, tmp_path, b, a, a) if three else _open(win, tmp_path, a, b)
    assert _wait(lambda: v._sheet_check == "done")
    tip = v.sheet_tabs.tabToolTip
    assert tip(0).startswith("수정된 셀 2개\n") and "Alt+PgDn" in tip(0)
    assert tip(2).startswith("변경된 시트입니다.") and "2개" not in tip(2)
    assert not tip(1).startswith("변경된")
    assert [v.sheet_tabs.tabText(i) for i in range(4)] == MONTHS
    v.panels["l" if three else "a"].table.columns_exclude_set.emit([2], True)
    assert tip(0).startswith("수정된 셀 1개\n") and v._count_changed() == 1
    v.panels["l" if three else "a"].table.columns_exclude_set.emit([1], True)
    assert tip(0).startswith("변경된 셀 없음\n")
    v.status.clearMessage()
    v.sheet_tabs.setCurrentIndex(2)
    assert _wait(_done(v))
    if three:                                            # 3파일은 다시 열면 제외 열이 풀린다 — 옛 수로 건너뛰지 않는다
        assert tip(0).startswith("변경된 시트입니다.")
        _key(v, "Alt+PgUp")
        assert v._current_sheet == "Jan" and _wait(_done(v)) and v._count_changed() == 2
    else:
        assert _key(v, "Alt+PgUp") == "이전 변경 시트가 없습니다.", "변경이 남지 않은 시트로 보냈다"
    v._run_refresh()
    assert v.sheet_tabs.tabToolTip(0).count("개") == 0, "다시 읽기 전의 수가 남았다"


def _leave_and_return(v):
    """둘째 시트로 갔다가 첫 시트로 — (떠나 있을 때의 툴팁, 다시 열어 센 수)."""
    v.status.clearMessage()
    v.sheet_tabs.setCurrentIndex(1)
    assert _wait(_done(v))
    tip = v.sheet_tabs.tabToolTip(0).split("\n")[0]
    v.status.clearMessage()
    v.sheet_tabs.setCurrentIndex(0)
    assert _wait(_done(v))
    return tip, v._count_changed()


def test_the_count_of_a_left_sheet_is_what_reopening_shows(win, tmp_path):
    """키를 바꾸면 화면의 제외 열만 풀리고 기억은 남는다 — 다시 열면 달라질 수를 툴팁에 두지 않는다."""
    a = {"Ventas": _lager(10), "Compras": _lager(10)}
    b = {"Ventas": _with_edits(a["Ventas"], [(2, 1), (3, 2)]), "Compras": _lager(10)}
    v = _open(win, tmp_path, a, b)
    assert _wait(lambda: v._sheet_check == "done")
    v.panel_a.table.columns_exclude_set.emit([1], True)
    assert _leave_and_return(v) == ("수정된 셀 1개", 1), "기억한 제외 열로 다시 여는 수는 그대로 둔다"
    v.status.clearMessage()
    v._on_key_col_changed(-1)
    assert _wait(lambda: v.status.currentMessage().startswith("키: ")) and v._count_changed() == 2
    tip, n = _leave_and_return(v)
    assert n == 1 and tip.startswith("변경된 시트입니다."), tip


@pytest.mark.parametrize("three", [False, True])
def test_leaving_while_comparing_again_drops_the_old_count(win, tmp_path, three):
    a = _lager(10)
    b = [a[0], ["L-000", 0, 0, "neu"], *a[1:]]
    a, b = {"Ventas": a, "Compras": a}, {"Ventas": b, "Compras": a}
    v = _open3(win, tmp_path, b, a, a) if three else _open(win, tmp_path, a, b)
    assert _wait(lambda: v._sheet_check == "done") and v._count_changed() == 4
    v._on_key_col_changed(-1)                            # 행 순서로 다시 비교하는 중에 떠난다
    tip, n = _leave_and_return(v)
    assert n > 4 and tip.startswith("변경된 시트입니다."), (tip, n)


def test_a_key_missing_in_the_middle_file_leaves_no_count(win, tmp_path):
    """3파일은 키를 가운데 파일의 열로 기억한다 — 거기 없는 열은 다시 열 때 다른 열이 된다."""
    base = _lager(10)
    left = [["Farbe" if i == 0 else f"f{i}", *r] for i, r in enumerate(_with_edits(base, [(2, 1)]))]
    v = _open3(win, tmp_path, {"Ventas": left, "Compras": base}, {"Ventas": base, "Compras": base},
               {"Ventas": base, "Compras": base})
    assert _wait(lambda: v._sheet_check == "done")
    v.status.clearMessage()
    v._on_key_col_changed(next(c for c, t in enumerate(v._col_meta3) if t[1] is None))
    assert _wait(_done(v))
    tip, n = _leave_and_return(v)
    assert tip.startswith("변경된 시트입니다.") or tip == v._change_counts().text(), (tip, n)


def test_a_late_sheet_check_of_the_old_workbook_is_ignored(win, tmp_path, monkeypatch):
    """판정이 도는 동안 시트가 줄어든 파일로 새로고침해도 옛 시트 번호가 탭에 남지 않는다."""
    from excelmerge import diff_view
    workers = []
    monkeypatch.setattr(diff_view.SheetDiffWorker, "run", lambda self: workers.append(self))
    a, b = _months({m: [(2, 1)] for m in MONTHS})
    v = _open(win, tmp_path, a, b)
    assert _wait(lambda: workers)
    late = v._sheet_diff_token
    for name, rows in (("a", _lager(10)), ("b", _with_edits(_lager(10), [(2, 1)]))):
        _book(tmp_path / f"{name}.xlsx", {"Jan": rows, "Feb": rows})
    v.status.clearMessage()
    v._run_refresh()
    v._on_sheet_diff_done(set(MONTHS), late, (v.panel_a.get_path(), v.panel_b.get_path()), MONTHS)
    assert v.sheet_tabs.changed_indices() == set()
    v._goto_changed_sheet(+1)
    assert v._sheet_check == "busy" and v._current_sheet == "Jan"
    assert _wait(_done(v))


def test_the_tooltip_follows_a_save(win, tmp_path):
    """저장이 함께 쓴 다른 시트의 수는 다시 열어 셀 때까지 지운다."""
    a, b = _months({"Jan": [(2, 1), (3, 1)], "Mar": [(4, 1)]})
    v = _open(win, tmp_path, a, b)
    assert _wait(lambda: v._sheet_check == "done")
    _key(v, "Alt+Down")
    QTest.keyClick(v.panel_a.table, Qt.Key_Right, Qt.AltModifier)
    v.status.clearMessage()
    v.sheet_tabs.setCurrentIndex(2)
    assert _wait(_done(v))
    _key(v, "Alt+Down")
    QTest.keyClick(v.panel_a.table, Qt.Key_Right, Qt.AltModifier)
    v.status.clearMessage()
    v._save_staged("b")                                  # 두 시트를 함께 쓴다
    assert _wait(_done(v))
    tip = v.sheet_tabs.tabToolTip
    assert tip(2).startswith("변경된 셀 없음\n")
    assert tip(0).startswith("변경된 시트입니다."), "저장으로 바뀐 시트의 옛 수가 남았다"
    v.status.clearMessage()
    _key(v, "Alt+PgUp")
    assert _wait(_done(v)) and tip(0).startswith("수정된 셀 1개\n")
    assert _key(v, "Alt+Down").startswith("변경 1/1")
