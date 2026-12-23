# -*- coding: utf-8 -*-
"""저장하지 않은 병합 준비를 조용히 버리지 않는다 — 2026-12-21 검수 tabs_loading-01 · sheets-01 ·
merge_save-05 · keys_columns-06.

  · 2파일에서 시트를 옮겨도 준비가 시트별로 남고(3파일 _sheet_cache 처럼), 저장은 그 시트들도 함께 쓴다.
  · 탭 닫기(Ctrl+W·✕) · 창 닫기 · F5 · 같은 탭에 파일·폴더 넣기 · 키 변경 전에 묻는다(기본 '아니요').
  · P4V 병합(결과 파일) 탭을 결과를 쓰지 않고 닫으면 P4V 병합이 끝나지 않는다고 묻는다.
  · 저장해서 준비가 0 이면 묻지 않는다.
모두 합성 데이터, offscreen. 확인 창의 답은 conftest 의 discard_answer 가 정한다.
"""
import time

import openpyxl
import pytest
from PyQt5.QtGui import QKeySequence
from PyQt5.QtWidgets import QApplication, QMessageBox, QShortcut

from excelmerge.constants import DIR_A2B, DIR_B2A
from excelmerge.diff3_engine import SRC_LEFT
from excelmerge.loaders import clear_values_cache, load_values_any


def _xlsx(path, sheets):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, rows in sheets.items():
        ws = wb.create_sheet(name)
        for r in rows:
            ws.append(r)
    wb.save(str(path))
    return str(path)


def _wait(pred, timeout=20.0):
    app = QApplication.instance()
    end = time.time() + timeout
    while time.time() < end:
        app.processEvents()
        if pred():
            return True
        time.sleep(0.01)
    return bool(pred())


def _vals(path, sheet):
    clear_values_cache()
    return load_values_any(path, None, sheet)


def _compared(view):
    return bool(view._diff_matrix) and view.status.currentMessage().startswith("비교 완료")


def _row_of(view, key):
    for r, row in enumerate(view._diff_matrix):
        if row[0][1] == key or row[0][2] == key:
            return r
    raise AssertionError(key)


def _shortcut(widget, seq):
    want = QKeySequence(seq)
    for sc in widget.findChildren(QShortcut):
        if sc.key() == want and sc.parent() is widget:
            return sc
    raise AssertionError(seq)


@pytest.fixture
def win(qapp, monkeypatch):
    from excelmerge import diff_view as dv
    from excelmerge import diff3_view as dv3
    from excelmerge.main_window import MainWindow
    for mod in (dv, dv3):
        for name in ("information", "warning", "critical"):
            monkeypatch.setattr(mod.QMessageBox, name, staticmethod(lambda *a, **k: None))
    monkeypatch.setattr(dv3.QMessageBox, "question", staticmethod(lambda *a, **k: QMessageBox.Yes))
    w = MainWindow()
    w.show()
    yield w
    w.close()
    w.deleteLater()
    qapp.processEvents()


S1_A = [["ID", "V"], ["1", "a1"], ["2", "a2"], ["3", "a3"]]
S1_B = [["ID", "V"], ["1", "b1"], ["2", "a2"], ["3", "b3"]]
S2_A = [["Key", "W"], ["k1", "x1"], ["k2", "x2"]]
S2_B = [["Key", "W"], ["k1", "y1"], ["k2", "x2"]]


@pytest.fixture
def pair(tmp_path):
    a = _xlsx(tmp_path / "a.xlsx", {"S1": S1_A, "S2": S2_A})
    b = _xlsx(tmp_path / "b.xlsx", {"S1": S1_B, "S2": S2_B})
    return a, b


def _open(win, a, b):
    view = win.open_file_compare(a, b)
    assert _wait(lambda: _compared(view))
    if view._current_sheet != "S1":
        _goto(view, "S1")
    return view


def _goto(view, name):
    view.sheet_tabs.setCurrentIndex(view._sheet_names.index(name))
    assert _wait(lambda: view._current_sheet == name and _compared(view)), view.status.currentMessage()


# ── 시트를 옮겨도 남는다 ──────────────────────────────────────────────────────

def test_staged_cells_survive_switching_sheets(win, pair):
    view = _open(win, *pair)
    r1 = _row_of(view, "1")
    view._staged[(r1, 1)] = DIR_A2B
    view._undo_stack.append(("stage", [(r1, 1)], DIR_A2B))
    _goto(view, "S2")
    assert not view._staged
    assert view.pending_cells() == 1, "다른 시트의 준비를 세지 않는다"
    _goto(view, "S1")
    assert view._staged == {(r1, 1): DIR_A2B}, "시트를 다녀오자 준비가 사라졌다"
    view._undo()                                         # Ctrl+Z 도 그 시트 것이 남아 있다
    assert not view._staged


def test_save_button_and_ctrl_s_write_every_sheet(win, pair, discard_answer):
    a, b = pair
    view = _open(win, a, b)
    view._staged[(_row_of(view, "1"), 1)] = DIR_A2B
    view._staged[(_row_of(view, "3"), 1)] = DIR_A2B
    _goto(view, "S2")
    assert view.panel_b.save_btn.isEnabled(), "다른 시트에만 준비가 있으면 저장 버튼이 꺼졌다"
    view._staged[(_row_of(view, "k1"), 1)] = DIR_A2B
    _shortcut(view, "Ctrl+S").activated.emit()
    assert _wait(lambda: not view._saving_now() and view._post_save_carry is None
                 and _compared(view)), view.status.currentMessage()
    assert _vals(b, "S1") == S1_A, "다른 시트의 준비를 쓰지 않았다"
    assert _vals(b, "S2") == S2_A
    assert view.pending_cells() == 0
    # 다시 열면 그 시트는 파일을 다시 읽고 병합 표시를 되살린다
    _goto(view, "S1")
    assert view._count_changed() == 0
    assert (_row_of(view, "1"), 1) in view._merged_cells
    assert (_row_of(view, "3"), 1) in view._merged_cells
    # 준비가 0 이면 닫을 때 묻지 않는다
    win._new_tab()
    win._close_view(view)
    assert win.tabs.indexOf(view) < 0
    assert not discard_answer.calls, discard_answer.calls


def test_other_direction_staged_on_a_saved_sheet_is_found_again(win, pair):
    a, b = pair
    view = _open(win, a, b)
    view._staged[(_row_of(view, "1"), 1)] = DIR_A2B      # B 에 쓴다
    view._staged[(_row_of(view, "3"), 1)] = DIR_B2A      # A 에 쓸 것 — B 를 저장해도 남아야 한다
    _goto(view, "S2")
    view._save_staged("b")
    assert _wait(lambda: not view._saving_now() and _compared(view))
    assert _vals(b, "S1")[1] == ["1", "a1"]
    assert view.pending_cells() == 1
    _goto(view, "S1")
    assert view._staged == {(_row_of(view, "3"), 1): DIR_B2A}
    assert (_row_of(view, "1"), 1) in view._merged_cells


def test_save_refuses_when_a_stashed_sheet_was_read_before_an_outside_change(win, pair):
    import os
    a, b = pair
    view = _open(win, a, b)
    view._staged[(_row_of(view, "1"), 1)] = DIR_A2B
    _goto(view, "S2")
    st = os.stat(b)
    os.utime(b, ns=(st.st_atime_ns, st.st_mtime_ns + 3_000_000_000))   # 밖에서 바뀜
    before = _vals(b, "S1")
    view._save_staged("b")
    assert not view._saving_now()
    assert _vals(b, "S1") == before


# ── 버리기 전에 묻는다 ────────────────────────────────────────────────────────

def _staged_tab(win, pair):
    view = _open(win, *pair)
    view._staged[(_row_of(view, "1"), 1)] = DIR_A2B
    view._set_save_btn_state()
    return view


def test_ctrl_w_asks_and_no_keeps_the_tab(win, pair, discard_answer):
    view = _staged_tab(win, pair)
    win._new_tab()
    win.tabs.setCurrentWidget(view)
    discard_answer.answer = False
    _shortcut(win, "Ctrl+W").activated.emit()
    assert win.tabs.indexOf(view) >= 0, "아니요인데 탭을 닫았다"
    assert view._staged
    assert discard_answer.calls and "병합 준비 셀이 1개" in discard_answer.calls[-1][1]
    discard_answer.answer = True
    win._close_view(view)                                 # ✕ 단추와 같은 길
    QApplication.instance().processEvents()
    assert win.tabs.indexOf(view) < 0


def test_window_close_asks_once_with_tab_and_cell_counts(win, pair, tmp_path, discard_answer):
    v1 = _staged_tab(win, pair)
    a2 = _xlsx(tmp_path / "a2.xlsx", {"S": S1_A})
    b2 = _xlsx(tmp_path / "b2.xlsx", {"S": S1_B})
    v2 = win.open_file_compare(a2, b2)
    assert _wait(lambda: _compared(v2))
    v2._staged[(_row_of(v2, "1"), 1)] = DIR_A2B
    v2._staged[(_row_of(v2, "3"), 1)] = DIR_A2B
    discard_answer.answer = False
    assert not win.close()
    assert win.isVisible()
    assert len(discard_answer.calls) == 1
    text = discard_answer.calls[0][1]
    assert "탭 2개" in text and "셀이 3개" in text, text
    assert v1._staged and v2._staged


def test_f5_asks_and_no_keeps_staged(win, pair, discard_answer):
    view = _staged_tab(win, pair)
    gen = view._compare_gen
    discard_answer.answer = False
    _shortcut(view, "F5").activated.emit()
    assert view._staged and view._compare_gen == gen, "아니요인데 다시 읽었다"
    discard_answer.answer = True
    _shortcut(view, "F5").activated.emit()
    assert _wait(lambda: _compared(view) and view._compare_gen != gen)
    assert not view._staged and view.pending_cells() == 0


def test_path_entry_and_drop_ask_and_no_restores_the_path(win, pair, tmp_path, discard_answer):
    view = _staged_tab(win, pair)
    a, b = pair
    other = _xlsx(tmp_path / "other.xlsx", {"S1": S1_A})
    discard_answer.answer = False
    view.panel_b.path_edit.setText(other)
    view.panel_b._on_path_entered()                       # 경로칸 Enter
    assert view.panel_b.get_path() == b, "아니요인데 경로칸이 남의 파일을 가리킨다"
    assert view._staged
    view.panel_b._on_file_dropped(other)                  # 끌어 놓기
    assert view.panel_b.get_path() == b and view._staged
    view.panel_b.path_edit.setText(str(tmp_path))         # 폴더 → 폴더 비교로 바뀌지 않는다
    view.panel_b._on_path_entered()
    assert win.tabs.indexOf(view) >= 0 and view.panel_b.get_path() == b
    assert len(discard_answer.calls) == 3
    discard_answer.answer = True
    view.panel_b._on_file_dropped(other)
    assert _wait(lambda: _compared(view) and view.panel_b.get_path() == other)
    assert not view._staged


def test_key_change_asks_and_no_keeps_key_and_staged(win, pair, discard_answer):
    view = _staged_tab(win, pair)
    discard_answer.answer = False
    view._on_key_col_changed(1)
    assert view._key_col == 0 and view._staged
    assert view.panel_a.table._key_col == 0 and view.panel_b.table._key_col == 0, "표의 키 표시가 옮겨 갔다"
    view._on_key_col_changed(-1)                          # 키 해제(행 순서)
    assert view._key_col == 0 and view._staged
    view._on_key_row_changed(1)
    assert view._key_row == 0 and view._staged
    assert len(discard_answer.calls) == 3
    discard_answer.answer = True
    view._on_key_col_changed(-1)
    assert view._key_col == -1 and not view._staged


def test_no_question_without_staged(win, pair, discard_answer):
    view = _open(win, *pair)
    win._new_tab()
    win._close_view(view)
    assert not discard_answer.calls


def test_exclusion_keeps_staged_without_asking(win, pair, discard_answer):
    view = _staged_tab(win, pair)
    view._on_columns_exclude_set([1], True)
    assert view._staged and not discard_answer.calls


# ── 3파일 · P4V ───────────────────────────────────────────────────────────────

def _compared3(view):
    return bool(view._matrix) and not view._computing and \
        view.status.currentMessage().startswith("비교 완료")


def test_p4v_result_tab_asks_before_closing_until_the_result_is_saved(win, tmp_path, discard_answer):
    base = [["ID", "V"], ["1", "a"], ["2", "b"]]
    left = [["ID", "V"], ["1", "L"], ["2", "b"]]
    right = [["ID", "V"], ["1", "a"], ["2", "R"]]
    l = _xlsx(tmp_path / "l.xlsx", {"S": left})
    b = _xlsx(tmp_path / "b.xlsx", {"S": base})
    r = _xlsx(tmp_path / "r.xlsx", {"S": right})
    res = str(tmp_path / "res.xlsx")
    view = win.open_merge3(l, b, r, res)
    assert _wait(lambda: _compared3(view))
    win._new_tab()
    discard_answer.answer = False
    win._close_view(view)
    assert win.tabs.indexOf(view) >= 0
    assert "병합이 완료되지 않습니다" in discard_answer.calls[-1][1]
    assert view.pending_cells() > 0, "자동 병합 준비를 세지 않는다"
    view._save()
    assert _wait(lambda: not view._saving_now())
    n = len(discard_answer.calls)
    win._close_view(view)
    assert len(discard_answer.calls) == n, "결과를 저장했는데 또 묻는다"
    assert win.tabs.indexOf(view) < 0


def test_three_way_f5_and_path_entry_ask(win, tmp_path, discard_answer):
    base = [["ID", "V"], ["1", "a"]]
    l = _xlsx(tmp_path / "l.xlsx", {"S": [["ID", "V"], ["1", "L"]]})
    b = _xlsx(tmp_path / "b.xlsx", {"S": base})
    r = _xlsx(tmp_path / "r.xlsx", {"S": base})
    view = win.open_merge3(l, b, r)
    assert _wait(lambda: _compared3(view))
    view._staged[(1, 1)] = SRC_LEFT
    discard_answer.answer = False
    session = view._session
    view._run_refresh()
    assert view._session == session and view._staged
    other = _xlsx(tmp_path / "o.xlsx", {"S": base})
    view.panel_b.path_edit.setText(other)
    view.panel_b._on_path_entered()
    assert view.panel_b.get_path() == b and view._staged
    assert len(discard_answer.calls) == 2
    view.panel_b.path_edit.setText(str(tmp_path))     # 폴더는 3파일이 받지 않는다 — 묻지 않는다
    view.panel_b._on_path_entered()
    assert len(discard_answer.calls) == 2 and view._staged


# ── 검수 보완 F1 ──────────────────────────────────────────────────────────────

def test_multi_sheet_save_writes_all_sheets_or_none(win, tmp_path):
    """여러 시트를 함께 저장하다 뒤 시트가 실패하면 앞 시트도 쓰지 않는다(사본에 모아 한 번에 바꾼다).
    예전엔 앞 시트가 이미 파일에 들어간 채 '작업 실패' 로 끝나, 다음 저장이 '밖에서 바뀜' 으로 막혔다."""
    a = _xlsx(tmp_path / "a.xlsx", {"S1": S1_A, "OnlyA": [["K", "V"], ["x", "1"], ["y", "2"]]})
    b = _xlsx(tmp_path / "b.xlsx", {"S1": S1_B})
    view = _open(win, a, b)
    _goto(view, "OnlyA")
    for r, row in enumerate(view._diff_matrix):
        for c in range(len(row)):
            view._staged[(r, c)] = DIR_A2B            # B 에 없는 시트 — 쓸 수 없다
    _goto(view, "S1")
    view._staged[(_row_of(view, "1"), 1)] = DIR_A2B
    with open(b, "rb") as f:
        before = f.read()
    view._save_staged("b")
    assert _wait(lambda: not view._saving_now() and not view._save_in_flight)
    with open(b, "rb") as f:
        assert f.read() == before, "뒤 시트가 실패했는데 앞 시트를 파일에 썼다"
    import os
    assert not [n for n in os.listdir(tmp_path) if "em_sheets" in n or "tmp_merge" in n]
    assert view._staged and view.pending_cells() > 1, "실패했는데 준비가 사라졌다"
    assert not view._changed_outside("b"), "앱 자신의 쓰기 때문에 다음 저장이 막힌다"


def test_multi_sheet_save_success_replaces_once(win, pair):
    a, b = pair
    view = _open(win, a, b)
    view._staged[(_row_of(view, "1"), 1)] = DIR_A2B
    _goto(view, "S2")
    view._staged[(_row_of(view, "k1"), 1)] = DIR_A2B
    view._save_staged("b")
    assert _wait(lambda: not view._saving_now() and view._post_save_carry is None and _compared(view))
    assert _vals(b, "S1")[1] == ["1", "a1"] and _vals(b, "S2")[1] == ["k1", "x1"]


def test_carried_other_direction_keeps_save_button_and_ctrl_s_reopens_the_sheet(win, pair, monkeypatch):
    """저장 뒤 '다시 찾을 것' 으로 옮겨진 반대 방향 준비 — 저장 버튼이 켜진 채 남고(3파일과 같다), Ctrl+S 는
    말없이 아무것도 안 하는 대신 그 시트를 다시 열어 준비를 되살린다. 닫을 때 묻는 준비와 같은 것을 센다."""
    from excelmerge import diff_view as dv
    shown = []
    monkeypatch.setattr(dv.QMessageBox, "information",
                        staticmethod(lambda *a, **k: shown.append(a[2] if len(a) > 2 else "")))
    a, b = pair
    view = _open(win, a, b)
    view._staged[(_row_of(view, "1"), 1)] = DIR_A2B
    view._staged[(_row_of(view, "3"), 1)] = DIR_B2A      # A 에 쓸 것
    _goto(view, "S2")
    view._staged[(_row_of(view, "k1"), 1)] = DIR_A2B
    view._save_staged("b")
    assert _wait(lambda: not view._saving_now() and view._post_save_carry is None and _compared(view))
    assert view.pending_cells() == 1
    assert view._sides_with_staged() == ["a"]
    assert view.panel_a.save_btn.isEnabled(), "닫을 때는 묻는 준비인데 저장 버튼이 꺼졌다"
    shown.clear()
    _shortcut(view, "Ctrl+S").activated.emit()
    assert shown and "다시 불러와야" in shown[-1], shown
    assert _wait(lambda: view._current_sheet == "S1" and _compared(view))
    assert view._staged == {(_row_of(view, "3"), 1): DIR_B2A}
    _shortcut(view, "Ctrl+S").activated.emit()
    assert _wait(lambda: not view._saving_now() and view._post_save_carry is None and _compared(view))
    assert _vals(a, "S1")[3] == ["3", "b3"]
    assert view.pending_cells() == 0


def test_p4v_after_saving_result_f5_does_not_claim_result_unsaved(win, tmp_path, discard_answer):
    """결과를 저장한 뒤 F5 로 자동 병합 준비가 다시 걸려도 '병합이 완료되지 않습니다' 라고 하지 않는다
    (결과 파일은 이미 있다). 남은 준비는 다른 탭처럼 칸 수로 묻는다."""
    base = [["ID", "V"], ["1", "a"], ["2", "b"]]
    l = _xlsx(tmp_path / "l.xlsx", {"S": [["ID", "V"], ["1", "L"], ["2", "b"]]})
    b = _xlsx(tmp_path / "b.xlsx", {"S": base})
    r = _xlsx(tmp_path / "r.xlsx", {"S": [["ID", "V"], ["1", "a"], ["2", "R"]]})
    view = win.open_merge3(l, b, r, str(tmp_path / "res.xlsx"))
    assert _wait(lambda: _compared3(view))
    assert view.result_unsaved()
    view._save()
    assert _wait(lambda: not view._saving_now())
    assert not view.result_unsaved()
    view._run_refresh()
    assert _wait(lambda: _compared3(view))
    assert view.pending_cells() > 0
    assert not view.result_unsaved(), "결과 파일을 썼는데 아직 저장하지 않았다고 한다"
    win._new_tab()
    discard_answer.answer = False
    win._close_view(view)
    assert "P4V" not in discard_answer.calls[-1][1]
    assert "병합 준비" in discard_answer.calls[-1][1]


def _select3(view, role, cell):
    from PyQt5.QtCore import QItemSelectionModel
    t = view.panels[role].table
    sm = t.selectionModel()
    sm.clearSelection()
    sm.select(t.model().index(*cell), QItemSelectionModel.Select)
    QApplication.processEvents()


def test_p4v_unmerge_after_saving_result_asks_before_close(win, tmp_path, discard_answer):
    """P4V 결과를 저장한 뒤 병합된 칸을 '병합 준비 취소'로 풀면 결과 파일에는 그 값이 그대로 남는다.
    준비 칸은 0 이어도 탭 닫기 · 창 닫기 · F5 가 묻는다(검수 보완 2회차 F1). 다시 저장하거나 Ctrl+Z 로
    되돌리면 묻지 않는다."""
    from excelmerge.diff3_view import ROLE_BASE
    l = _xlsx(tmp_path / "l.xlsx", {"S": [["ID", "V"], ["1", "L"], ["2", "b"]]})
    b = _xlsx(tmp_path / "b.xlsx", {"S": [["ID", "V"], ["1", "a"], ["2", "b"]]})
    r = _xlsx(tmp_path / "r.xlsx", {"S": [["ID", "V"], ["1", "a"], ["2", "R"]]})
    res = str(tmp_path / "res.xlsx")
    view = win.open_merge3(l, b, r, res)
    assert _wait(lambda: _compared3(view))
    view._save()
    assert _wait(lambda: not view._saving_now())
    assert not view.result_unsaved() and view.pending_cells() == 0
    mg = view._targets[ROLE_BASE][1]
    cell = sorted(mg)[0]
    _select3(view, ROLE_BASE, cell)
    view._unstage_selected()
    assert view.pending_cells() == 0 and view.unmerged_unsaved() == 1
    win._new_tab()
    discard_answer.answer = False
    win._close_view(view)
    assert win.tabs.indexOf(view) >= 0, "병합을 푼 칸을 저장하지 않았는데 묻지 않고 닫았다"
    assert "병합을 취소한 셀 1개" in discard_answer.calls[-1][1]
    n = len(discard_answer.calls)
    assert not win._confirm_close([view], window=True)
    assert len(discard_answer.calls) == n + 1 and "병합을 취소한 셀 1개" in discard_answer.calls[-1][1]
    view._run_refresh()                    # F5 도 묻고, 아니요면 그대로
    assert "병합을 취소한 셀 1개" in discard_answer.calls[-1][1]
    assert view.unmerged_unsaved() == 1
    # Ctrl+Z 로 되돌리면 푼 것이 없다
    view._undo_last()
    assert view.unmerged_unsaved() == 0
    n = len(discard_answer.calls)
    assert win._confirm_close([view])
    assert len(discard_answer.calls) == n
    # 다시 풀고 저장하면 결과에서 빠지고 더는 묻지 않는다
    _select3(view, ROLE_BASE, cell)
    view._unstage_selected()
    assert view.unmerged_unsaved() == 1
    view._save()
    assert _wait(lambda: not view._saving_now())
    assert view.unmerged_unsaved() == 0
    assert _vals(res, "S")[1] == ["1", "a"]
    n = len(discard_answer.calls)
    assert win._confirm_close([view], window=True)
    assert len(discard_answer.calls) == n


def _goto3(view, name):
    view.sheet_tabs.setCurrentIndex(view._sheet_names.index(name))
    assert _wait(lambda: view._current_sheet == name and _compared3(view))


def test_p4v_unmerge_same_cell_on_two_sheets_counts_both(win, tmp_path, discard_answer):
    """두 시트에서 같은 좌표의 병합을 풀면 2칸으로 센다. 한 시트에서 Ctrl+Z 해도 다른 시트의 기록은
    남아 닫기·F5 가 묻는다(검수 보완 3회차 F1 — 예전엔 칸 좌표만 기록해 1칸으로 세고, Ctrl+Z 가
    다른 시트 기록까지 지워 묻지 않고 닫혔다)."""
    from excelmerge.diff3_view import ROLE_BASE
    base = [["ID", "V", "X"], ["1", "a", "x"], ["2", "b", "y"], ["3", "c", "z"]]
    left = [["ID", "V", "X"], ["1", "L", "x"], ["2", "b", "y"], ["3", "c", "z"]]
    right = [["ID", "V", "X"], ["1", "a", "x"], ["2", "R", "y"], ["3", "c", "Z"]]
    l = _xlsx(tmp_path / "l.xlsx", {"S1": left, "S2": left})
    b = _xlsx(tmp_path / "b.xlsx", {"S1": base, "S2": base})
    r = _xlsx(tmp_path / "r.xlsx", {"S1": right, "S2": right})
    res = str(tmp_path / "res.xlsx")
    view = win.open_merge3(l, b, r, res)
    assert _wait(lambda: _compared3(view))
    _goto3(view, "S2")
    assert _wait(lambda: view._unvisited_changed_sheets() is not None)   # 시트 판정이 끝나야 저장이 시작된다
    view._save()
    assert _wait(lambda: not view._saving_now())
    assert _vals(res, "S2")[1] == ["1", "L", "x"]
    cell = sorted(view._targets[ROLE_BASE][1])[0]
    _select3(view, ROLE_BASE, cell)
    view._unstage_selected()
    assert view.unmerged_unsaved() == 1
    _goto3(view, "S1")
    assert cell in view._targets[ROLE_BASE][1]
    _select3(view, ROLE_BASE, cell)
    view._unstage_selected()
    assert view.unmerged_unsaved() == 2, "두 시트에서 푼 칸을 한 칸으로 셌다"
    view._undo_last()                      # S1 의 해제만 되돌린다
    assert view.unmerged_unsaved() == 1
    assert cell in view._targets[ROLE_BASE][1]
    win._new_tab()
    discard_answer.answer = False
    n = len(discard_answer.calls)
    assert not win._confirm_close([view], window=True)
    assert len(discard_answer.calls) == n + 1 and "병합을 취소한 셀 1개" in discard_answer.calls[-1][1]
    view._run_refresh()
    assert "병합을 취소한 셀 1개" in discard_answer.calls[-1][1]
    # 다시 저장하면 S2 의 푼 칸이 결과에서 빠지고 더는 묻지 않는다
    view._save()
    assert _wait(lambda: not view._saving_now())
    assert view.unmerged_unsaved() == 0
    assert _vals(res, "S2")[1] == ["1", "a", "x"]
    assert _vals(res, "S1")[1] == ["1", "L", "x"]


def test_p4v_key_change_releasing_saved_merge_asks_before_close(win, tmp_path, discard_answer):
    """P4V 결과를 저장한 뒤 키 열을 바꿔 새 키로 다시 찾지 못한 병합이 풀리면, 그 칸은 '병합을 푼 칸'
    으로 세어 닫기·F5 가 묻는다(검수 보완 3회차 F1 — 예전엔 저장 버튼과 안내만 켜지고 묻지 않았다)."""
    from excelmerge.diff3_view import ROLE_BASE
    base = [["ID", "V", "X"], ["1", "a", "x"], ["2", "b", "y"], ["3", "c", "z"]]
    left = [["ID", "V", "X"], ["1", "L", "x"], ["2", "b", "y"], ["3", "c", "z"]]
    right = [["ID", "V", "X"], ["1", "a", "x"], ["2", "R", "y"], ["3", "c", "Z"]]
    l = _xlsx(tmp_path / "l.xlsx", {"S1": left})
    b = _xlsx(tmp_path / "b.xlsx", {"S1": base})
    r = _xlsx(tmp_path / "r.xlsx", {"S1": right})
    res = str(tmp_path / "res.xlsx")
    view = win.open_merge3(l, b, r, res)
    assert _wait(lambda: _compared3(view))
    view._save()
    assert _wait(lambda: not view._saving_now())
    assert view.unmerged_unsaved() == 0 and view.pending_cells() == 0
    view._on_key_col_changed(1)            # V 열을 키로 — 값이 바뀐 행은 새 키로 짝이 달라진다
    assert _wait(lambda: _compared3(view) and view._carry is None)
    assert view._dirty_t[ROLE_BASE]
    lost = view.unmerged_unsaved()
    assert lost >= 1, "키 변경으로 풀린 병합을 세지 않았다"
    assert view.pending_cells() == 0
    win._new_tab()
    discard_answer.answer = False
    n = len(discard_answer.calls)
    assert not win._confirm_close([view], window=True)
    assert len(discard_answer.calls) == n + 1
    assert f"병합을 취소한 셀 {lost}개" in discard_answer.calls[-1][1]
    view._run_refresh()
    assert len(discard_answer.calls) == n + 2


def test_stage_into_sheet_missing_in_target_is_refused(win, tmp_path, monkeypatch):
    """받는 파일에 없는 시트에서는 병합 준비를 받지 않는다(3파일과 같음). 예전엔 받아 두고 저장할
    때마다 '작업 실패'로 막혀 다른 시트의 정상 준비까지 저장하지 못했다(검수 보완 2회차 F1)."""
    from excelmerge import diff_view as dv
    shown = []
    monkeypatch.setattr(dv.QMessageBox, "information",
                        staticmethod(lambda _p, _t, text, *a, **k: shown.append(text)))
    a = _xlsx(tmp_path / "a.xlsx", {"S1": S1_A, "OnlyA": [["ID", "V"], ["1", "x"]]})
    b = _xlsx(tmp_path / "b.xlsx", {"S1": S1_B})
    view = _open(win, a, b)
    _goto(view, "OnlyA")
    every = {(r, c) for r in range(len(view._diff_matrix)) for c in range(len(view._diff_matrix[r]))}
    monkeypatch.setattr(view.panel_a.table, "get_selected_cells", lambda: set(every))
    view._stage_selected(DIR_A2B)
    assert not view._staged and view.pending_cells() == 0
    assert shown and "B 파일에 'OnlyA' 시트가 없어" in shown[-1], shown
    view._stage_selected(DIR_B2A)                  # A 로는 받을 수 있다(A 에 시트가 있다)
    assert view._staged
