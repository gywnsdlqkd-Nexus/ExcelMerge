# -*- coding: utf-8 -*-
"""경로칸의 글자는 지금 비교하는 파일이 아니다(v242).

경로칸에 새 파일을 넣고 뜬 질문 창이 열려 있거나 Enter 를 누르기 전일 때 저장 · 읽기가 끝나면, 경로칸에 적힌 새 경로와
다르다는 이유로 결과를 버렸다 — 화면이 비거나 남은 병합 준비가 풀렸다. 새 경로는 받아들인 뒤에만 쓴다. 합성 데이터만 쓴다."""
import os
import time

import pytest
from PyQt5.QtWidgets import QApplication, QMessageBox

from excelmerge import confirm
from excelmerge import prefs
from excelmerge.constants import DIR_A2B, DIR_B2A
from test_pending_staged import _compared, _compared3, _vals, _wait, _xlsx

A = [["ID", "V", "W"], ["1", "a1", "x"], ["2", "a2", "y"], ["3", "a3", "z"]]
B = [["ID", "V", "W"], ["1", "b1", "x"], ["2", "b2", "y"], ["3", "a3", "z"]]


@pytest.fixture
def win(qapp, monkeypatch):
    from excelmerge.main_window import MainWindow
    seen = []
    for name in ("information", "warning", "critical"):
        monkeypatch.setattr(QMessageBox, name, staticmethod(lambda *a, _n=name, **k: seen.append((_n, *a[1:3]))))
    w = MainWindow()
    w.seen = seen
    w.show()
    yield w
    monkeypatch.setattr(confirm, "ask_discard", lambda *a, **k: True)
    w.close()
    w.deleteLater()
    qapp.processEvents()


@pytest.fixture
def files(tmp_path):
    return [_xlsx(tmp_path / f"{n}.xlsx", {"S": rows}) for n, rows in (("a", A), ("b", B), ("other", A))]


@pytest.fixture
def ask(monkeypatch):
    """질문 창이 떠 있는 동안 until() 이 참이 될 때까지 앱이 계속 돈다."""
    class Ask:
        answer, until, calls = False, staticmethod(lambda: True), 0

    def question(*_a, **_k):
        Ask.calls += 1
        assert _wait(Ask.until, 6), "질문 창이 떠 있는 동안 끝나야 할 일이 끝나지 않았다"
        return Ask.answer
    monkeypatch.setattr(confirm, "ask_discard", question)
    return Ask


def _open(win, a, b):
    v = win.open_file_compare(a, b)
    assert _wait(lambda: _compared(v))
    return v


def _both_ways(v):
    """1 은 B 로, 2 는 A 로."""
    v._staged[(1, 1)], v._staged[(2, 1)] = DIR_A2B, DIR_B2A
    v._set_save_btn_state()


def _enter(v, side, path, how="enter"):
    p = v.panels[side]
    if how == "history":
        p._on_history_pick(path)
    elif how == "drop":
        p._on_file_dropped(path)
    else:
        p.path_edit.setText(path)
        p._on_path_entered()


def _reloaded(v):
    return not v._save_in_flight and v._load_worker is not None and _compared(v) \
        and "저장 후 다시 비교함" in v.status.currentMessage()


def _shown(v, a, b):
    """두 파일이 그대로 열려 있고 표가 있다."""
    assert [v.panels[s].path_edit.text() for s in "ab"] == [a, b]
    assert v._diff_matrix and [v.panels[s].table.model().display_text(2, 0) for s in "ab"] == ["2", "2"]
    assert v.diff_only_btn.isEnabled() and v._compared_paths == (a, b)


# ── 질문 창이 떠 있는 동안 ─────────────────────────────────────────────────────────

@pytest.mark.parametrize("how", ["enter", "history", "drop"])
@pytest.mark.parametrize("side", ["a", "b"])
def test_no_while_saving_keeps_the_rest_of_the_staged_cells(win, files, ask, how, side):
    a, b, other = files
    v = _open(win, a, b)
    _both_ways(v)
    v._save_staged("b")
    ask.until = lambda: _reloaded(v)
    _enter(v, side, other, how)
    assert ask.calls == 1
    _shown(v, a, b)
    assert list(v._staged.values()) == [DIR_B2A] and not v._stale_after_save
    v._save_staged("a")
    assert _wait(lambda: _vals(a, "S")[2][1] == "b2" and not v._save_in_flight)
    assert _vals(b, "S")[1][1] == "a1" and not [s for s in win.seen if s[0] != "information"]


@pytest.mark.parametrize("how", ["enter", "history", "drop"])
def test_no_while_reading_after_a_save_does_not_blank_the_table(win, files, ask, how):
    a, b, other = files
    v = _open(win, a, b)
    _both_ways(v)
    v._save_staged("b")
    assert _wait(lambda: not v._save_in_flight)
    assert not v._diff_matrix and v.pending_cells() == 1, "전제: 다시 읽는 중이고 준비가 남아 있다"
    ask.until = lambda: _reloaded(v)
    _enter(v, "b", other, how)
    assert ask.calls == 1
    _shown(v, a, b)
    assert list(v._staged.values()) == [DIR_B2A]


def test_no_to_a_folder_while_saving(win, files, ask, tmp_path):
    a, b, _other = files
    v = _open(win, a, b)
    _both_ways(v)
    v._save_staged("b")
    ask.until = lambda: _reloaded(v)
    _enter(v, "a", str(tmp_path))
    _shown(v, a, b)
    assert list(v._staged.values()) == [DIR_B2A] and win.tabs.indexOf(v) >= 0


def test_yes_while_saving_opens_the_new_file(win, files, ask):
    a, b, other = files
    v = _open(win, a, b)
    _both_ways(v)
    v._save_staged("b")
    ask.answer, ask.until = True, lambda: _reloaded(v)
    _enter(v, "b", other)
    assert _wait(lambda: v._compared_paths == (a, other) and _compared(v))
    assert not v.pending_cells() and _vals(b, "S")[1][1] == "a1" and _vals(a, "S") == A


def test_the_notice_about_a_missing_path_does_not_drop_the_table(win, files, monkeypatch, tmp_path):
    a, b, _other = files
    v = win.open_file_compare(a, b)
    monkeypatch.setattr(QMessageBox, "warning", staticmethod(lambda *_a, **_k: _wait(lambda: v._load_worker and _compared(v), 5)))
    _enter(v, "b", str(tmp_path / "none.xlsx"))
    _shown(v, a, b)


def test_no_says_only_what_is_true(win, files, ask):
    """떠 있는 동안 저장이 끝나 남은 준비가 없으면 '유지됩니다' 라고 하지 않는다."""
    a, b, other = files
    v = _open(win, a, b)
    v._staged[(1, 1)] = DIR_A2B
    v._save_staged("b")
    ask.until = lambda: _reloaded(v)
    _enter(v, "b", other)
    assert not v.pending_cells() and v.status.currentMessage() == "파일 변경이 취소되었습니다."


# ── Enter 를 누르기 전 ────────────────────────────────────────────────────────────

def test_typing_while_the_files_are_read(win, files):
    a, b, _other = files
    v = win.open_file_compare(a, b)
    v.panel_b.path_edit.setText("C:/typ")
    assert _wait(lambda: _compared(v), 5)
    assert v.panel_b.path_edit.text() == "C:/typ" and v._compared_paths == (a, b)


def test_typing_while_one_file_is_read(win, files):
    v = win.open_file_compare(files[0], "")
    v.panel_a.path_edit.setText("C:/typ")
    assert _wait(lambda: v._preview_data["a"], 5)


def test_typing_while_saving_keeps_the_staged_cells_but_not_the_save(win, files):
    a, b, _other = files
    v = _open(win, a, b)
    _both_ways(v)
    v._save_staged("b")
    v.panel_a.path_edit.setText("C:/typ")
    assert _wait(lambda: _reloaded(v), 5)
    assert list(v._staged.values()) == [DIR_B2A] and v.panel_a.path_edit.text() == "C:/typ"
    v._save_staged("a")                       # 적힌 경로가 비교한 파일과 다르면 저장하지 않는다
    assert ("warning", "저장 중단") in [s[:2] for s in win.seen] and _vals(a, "S") == A
    v.panel_a.path_edit.setText(a)
    v._save_staged("a")
    assert _wait(lambda: _vals(a, "S")[2][1] == "b2" and not v._save_in_flight)


def test_typing_after_a_new_file_is_taken_while_saving(win, files, ask):
    a, b, other = files
    v = _open(win, a, b)
    v._staged[(1, 1)] = DIR_A2B
    v._save_staged("b")
    ask.answer = True
    _enter(v, "b", other)
    v.panel_b.path_edit.setText("C:/typ")
    assert _wait(lambda: v._compared_paths == (a, other) and _compared(v), 5)


def test_the_key_is_remembered_for_the_compared_file(win, files):
    a, b, _other = files
    v = _open(win, a, b)
    v.panel_b.path_edit.setText("C:/typ")
    v._on_key_col_changed(2)
    assert _wait(lambda: v._shown_token == v._diff_token)
    assert [prefs.load_sheet_key2(p, "S") for p in (a, b)] == [prefs.load_sheet_key2(a, "S")] * 2 != [None] * 2
    assert prefs.load_sheet_key2("C:/typ", "S") is None


def test_another_sheet_opens_from_the_compared_files(win, tmp_path):
    two = {"S": A, "T": A}
    a, b = _xlsx(tmp_path / "a.xlsx", two), _xlsx(tmp_path / "b.xlsx", {"S": A, "T": B})
    v = _open(win, a, b)
    v.panel_b.path_edit.setText("C:/typ")
    v.sheet_tabs.setCurrentIndex(1)
    assert _wait(lambda: v._current_sheet == "T" and _compared(v), 5)
    assert v._compared_paths == (a, b) and not win.seen


# ── 새로고침 ─────────────────────────────────────────────────────────────────────

def test_f5_opens_the_typed_path_and_takes_it(win, files, ask):
    a, b, other = files
    v = _open(win, a, b)
    v.panel_b.path_edit.setText(other)
    v.refresh_btn.click()
    assert _wait(lambda: v._compared_paths == (a, other) and _compared(v))
    v._staged[(1, 1)] = DIR_A2B
    _enter(v, "b", b)                         # 거절하면 새로고침으로 연 파일로 되돌아온다
    assert ask.calls == 1 and v.panel_b.path_edit.text() == other


@pytest.mark.parametrize("hidden", [False, True])
def test_an_automatic_refresh_does_not_open_a_half_typed_path(win, files, hidden):
    a, b, _other = files
    v = _open(win, a, b)
    v.panel_b.path_edit.setText("C:/typ")
    if hidden:
        win._new_tab()
    gen = v._compare_gen
    v.on_files_changed_outside([os.path.normcase(os.path.abspath(b))])
    if hidden:
        win.tabs.setCurrentWidget(v)
    assert v._compare_gen == gen + 1
    assert _wait(lambda: v._load_worker and _compared(v), 5)
    assert v._compared_paths == (a, b) and v.panel_b.path_edit.text() == "C:/typ" and not win.seen


def _type(v, **paths):
    for side, p in paths.items():
        v.panels[side].path_edit.setText(p)


# ── 여러 칸에 적고 한 번에 열기 ─────────────────────────────────────────────────────

@pytest.mark.parametrize("quote", ["", '"'])
@pytest.mark.parametrize("side", ["a", "b"])
def test_two_typed_paths_open_with_one_enter_in_a_new_tab(win, files, side, quote):
    a, b, _other = files
    v = win.tabs.currentWidget()
    _type(v, a=quote + a + quote, b=quote + b + quote)
    v.panels[side]._on_path_entered()
    assert _wait(lambda: _compared(v), 5)
    _shown(v, a, b)
    assert not win.seen


@pytest.mark.parametrize("how", ["enter", "history", "drop"])
def test_a_typed_path_opens_when_the_other_side_gets_a_file(win, files, tmp_path, how):
    a, b, other = files
    new = _xlsx(tmp_path / "new.xlsx", {"S": B})
    v = _open(win, a, b)
    _type(v, a=other)
    _enter(v, "b", new, how)
    assert _wait(lambda: v._compared_paths == (other, new) and _compared(v), 5)
    _shown(v, other, new)
    assert win.tabs.tabText(win.tabs.indexOf(v)) == "other.xlsx"


def test_a_cleared_side_stays_empty_when_the_other_side_gets_a_file(win, files):
    a, b, other = files
    v = _open(win, a, b)
    _type(v, b="")
    _enter(v, "a", other)
    assert _wait(lambda: v._preview_data["a"], 5)
    assert v.panel_b.get_path() == "" and not v._diff_matrix


def test_the_box_returns_to_the_last_file_that_was_there(win, files, tmp_path):
    a, b, _other = files
    v = _open(win, a, b)
    _type(v, b=str(tmp_path / "typo.xlsx"))
    v.refresh_btn.click()                                  # 없는 파일이라고 알리고 표를 비운다
    assert _wait(lambda: "critical" in [s[0] for s in win.seen], 5)
    _enter(v, "b", str(tmp_path / "typo2.xlsx"))
    assert v.panel_b.path_edit.text() == b
    assert win.tabs.tabText(win.tabs.indexOf(v)) == "a.xlsx"
    v.refresh_btn.click()
    assert _wait(lambda: _compared(v), 5)
    _shown(v, a, b)


def test_the_tab_title_returns_with_the_path(win, files, tmp_path):
    a, b, _other = files
    v = _open(win, a, b)
    _type(v, a=str(tmp_path / "typo.xlsx"))
    v.refresh_btn.click()
    assert _wait(lambda: "critical" in [s[0] for s in win.seen], 5)
    assert win.tabs.tabText(win.tabs.indexOf(v)) == "typo.xlsx"
    _enter(v, "a", str(tmp_path / "typo2.xlsx"))
    assert v.panel_a.path_edit.text() == a and win.tabs.tabText(win.tabs.indexOf(v)) == "a.xlsx"


@pytest.mark.parametrize("side", ["a", "b"])
def test_clearing_one_box_and_f5_while_reading(win, files, side):
    a, b, _other = files
    v = _open(win, a, b)
    v.refresh_btn.click()
    _type(v, **{side: ""})
    v.refresh_btn.click()
    left = "ab".replace(side, "")
    assert _wait(lambda: v._preview_data[left], 5)
    assert not v.panels[side].table.model().display_text(1, 0) and v.panels[left].table.model().display_text(1, 0) == "1"


@pytest.mark.parametrize("how", ["typing", "enter"])
def test_the_cursor_stays_in_the_box_while_a_path_is_typed(win, files, how):
    a, b, other = files
    v = _open(win, a, b)
    box = v.panel_a.path_edit
    v.refresh_btn.click()
    box.setFocus()
    assert QApplication.focusWidget() is box
    if how == "typing":
        box.setText("C:/typ")
    else:
        _enter(v, "a", other)
    assert _wait(lambda: v._load_worker and _compared(v), 5)
    assert QApplication.focusWidget() is (v.panel_a.table if how == "enter" else box)


@pytest.mark.parametrize("act", ["f5", "sheet", "save", "drop", "outside"])
def test_the_cursor_in_the_find_box_does_not_move_to_a_path(win, tmp_path, act):
    """비교를 다시 시작하면 찾기 칸이 꺼진다 — 포커스가 경로칸으로 옮겨 가면 이어 친 글자가 경로를 덮는다."""
    a, b, other = (_xlsx(tmp_path / f"{n}.xlsx", {"S": rows, "T": A}) for n, rows in (("a", A), ("b", B), ("other", A)))
    v = _open(win, a, b)
    if act == "save":
        v._staged[(1, 1)] = DIR_A2B
    v.find_edit.setFocus()
    assert QApplication.focusWidget() is v.find_edit
    gen = v._compare_gen
    seen = []

    def note(_old, new):
        seen.append(new)
    QApplication.instance().focusChanged.connect(note)
    try:
        {"f5": v.refresh_btn.click, "sheet": lambda: v.sheet_tabs.setCurrentIndex(1), "save": lambda: v._save_staged("b"),
         "drop": lambda: v.panel_b._on_file_dropped(other),
         "outside": lambda: v.on_files_changed_outside([os.path.normcase(os.path.abspath(b))])}[act]()
        assert _wait(lambda: v._compare_gen > gen and v._load_worker and _compared(v)
                     and not getattr(v, "_save_in_flight", False), 8)
    finally:
        QApplication.instance().focusChanged.disconnect(note)
    assert QApplication.focusWidget() is v.panel_a.table
    assert not {v.panel_a.path_edit, v.panel_b.path_edit} & set(seen)


@pytest.fixture
def slow(win, monkeypatch):
    """파일 읽기를 늦춘다 — 읽는 동안 하는 일을 시험한다. 창이 활성이 되는 이벤트도 먼저 처리한다."""
    win.activateWindow()
    assert _wait(win.isActiveWindow, 5)
    import excelmerge.diff3_view as d3
    import excelmerge.diff_view as d2
    for mod, name in ((d2, "LoadWorker"), (d3, "Load3Worker")):
        cls = getattr(mod, name)

        def run(self, _r=cls.run):
            time.sleep(0.4)
            _r(self)
        monkeypatch.setattr(cls, "run", run)


def _another(win, files, three):
    a, b, other = files
    return win.open_merge3(a, b, other) if three else win.open_file_compare(a, b)


def _ended(v, three):
    return (_compared3(v) and v._matrix) if three else _compared(v)


@pytest.mark.parametrize("three", [False, True])
def test_a_compare_that_ends_behind_does_not_take_the_cursor(win, files, slow, three):
    v = _another(win, files, three)
    front = win._new_tab()
    _wait(lambda: False, 0.05)
    box = front.panel_a.path_edit
    box.setFocus()
    assert QApplication.focusWidget() is box and not _ended(v, three)
    assert _wait(lambda: _ended(v, three), 8)
    assert QApplication.focusWidget() is box
    win.tabs.setCurrentWidget(v)
    assert QApplication.focusWidget() is (v.panel_b if three else v.panel_a).table


@pytest.mark.parametrize("away", ["stay", "program", "tab"])
@pytest.mark.parametrize("three", [False, True])
def test_the_cursor_leaves_the_box_of_an_opened_path(win, files, slow, three, away):
    front = win.tabs.currentWidget()
    v = _another(win, ("", "", ""), three)
    if v is front:
        front = win._new_tab()
        win.tabs.setCurrentWidget(v)
    _wait(lambda: False, 0.05)
    boxes = [p.path_edit for p in v.panels.values()]
    for box, path in zip(boxes, files):
        box.setText(path)
    boxes[-1].setFocus()
    list(v.panels.values())[-1]._on_path_entered()
    if away == "program":
        QApplication.setActiveWindow(None)
    elif away == "tab":
        win.tabs.setCurrentWidget(front)
    assert _wait(lambda: _ended(v, three), 8)
    QApplication.setActiveWindow(win)
    win.tabs.setCurrentWidget(v)
    assert QApplication.focusWidget() is (v.panel_b if three else v.panel_a).table


@pytest.mark.parametrize("three", [False, True])
def test_a_path_being_typed_keeps_the_cursor_behind_another_program(win, files, slow, three):
    v = _another(win, files, three)
    box = v.panel_a.path_edit if not three else v.panel_b.path_edit
    box.setFocus()
    box.setText("C:/half")
    QApplication.setActiveWindow(None)
    assert QApplication.focusWidget() is None
    assert _wait(lambda: _ended(v, three), 8)
    QApplication.setActiveWindow(win)
    assert QApplication.focusWidget() is box


@pytest.mark.parametrize("three", [False, True])
def test_a_drop_from_another_program_does_not_move_the_find_cursor_to_a_path(win, files, slow, tmp_path, three):
    v = _another(win, files, three)
    assert _wait(lambda: _ended(v, three), 8)
    v.find_edit.setFocus()
    QApplication.setActiveWindow(None)
    v.panel_b._on_file_dropped(_xlsx(tmp_path / "new.xlsx", {"S": B}))
    QApplication.setActiveWindow(win)
    assert QApplication.focusWidget() is (v.panel_b if three else v.panel_a).table


@pytest.mark.parametrize("fail", [False, True])
@pytest.mark.parametrize("left", ["a", "b"])
def test_the_find_box_works_when_one_file_is_left_after_a_save(win, files, monkeypatch, left, fail):
    a, b, _other = files
    v = _open(win, a, b)
    v._staged[(1, 1)] = DIR_A2B
    if fail:
        monkeypatch.setattr(v, "_on_staged_saved", lambda *_a, **_k: v._on_save_error("저장하지 못했습니다."))
    v._save_staged("b")
    _type(v, **{"ab".replace(left, ""): ""})
    v.refresh_btn.click()
    assert _wait(lambda: not v._save_in_flight and v._preview_data[left], 5)
    _wait(lambda: False, 0.3)
    assert v.find_edit.isEnabled() and not v.diff_only_btn.isEnabled()


def test_the_bar_ends_when_the_file_being_read_is_removed(win, files, monkeypatch):
    import excelmerge.diff_view as d2
    a, b, _other = files
    run = d2.PreviewWorker.run

    def late(self):
        if self.path == a:
            time.sleep(0.5)
            self.progress_n.emit(1, 1)
        run(self)
    monkeypatch.setattr(d2.PreviewWorker, "run", late)
    v = win.open_file_compare(a, "")
    v.panel_a.path_edit.setText("")
    _enter(v, "b", b)
    assert _wait(lambda: v._preview_data["b"], 5)
    _wait(lambda: False, 1.0)
    assert v.status.progress is None and "A 파일" not in v.status.currentMessage()


def test_f5_with_one_file_keeps_the_place_and_the_find_box(win, tmp_path):
    a = _xlsx(tmp_path / "a.xlsx", {"S": [["ID"], *[[f"a{i}"] for i in range(400)]]})
    v = win.open_file_compare(a, "")
    assert _wait(lambda: v._preview_data["a"], 5)
    bar = v.panel_a.table.verticalScrollBar()
    bar.setValue(150)
    v.find_edit.setFocus()
    v._preview_data["a"] = []
    v.refresh_btn.click()
    assert _wait(lambda: v._preview_data["a"], 5)
    assert bar.value() == 150 and QApplication.focusWidget() is v.find_edit


def test_one_file_left_after_a_compare_was_put_off_by_a_save(win, files, ask):
    """저장 중에 새 파일을 받아들인 뒤 다른 칸을 비우면, 저장이 끝난 뒤 빈 파일과 비교해 모든 행이 삭제된 것으로 보였다."""
    a, b, other = files
    v = _open(win, a, b)
    v._staged[(1, 1)] = DIR_A2B
    v._save_staged("b")
    ask.answer = True
    v.panel_a._on_file_dropped(other)
    _type(v, b="")
    v.refresh_btn.click()
    assert _wait(lambda: not v._save_in_flight and v._preview_data["a"], 5)
    _wait(lambda: False, 0.5)
    assert not v._diff_matrix and not v.diff_only_btn.isEnabled() and _vals(b, "S")[1][1] == "a1"


def test_the_saved_file_left_alone_shows_what_was_saved(win, files):
    a, b, _other = files
    v = _open(win, a, b)
    v._staged[(1, 1)] = DIR_A2B
    v._save_staged("b")
    _type(v, a="")
    v.refresh_btn.click()
    assert _wait(lambda: not v._save_in_flight and v.panel_b.table.model().display_text(1, 1) == "a1", 5)
    assert not v._diff_matrix and not v.panel_a.table.model().display_text(1, 0)


@pytest.mark.parametrize("side", ["a", "b"])
def test_two_typed_folders_open_with_one_enter(win, tmp_path, side):
    dirs = [tmp_path / n for n in "ab"]
    for d in dirs:
        d.mkdir()
        _xlsx(d / "f.xlsx", {"S": A})
    v = win.tabs.currentWidget()
    _type(v, a=str(dirs[0]), b=str(dirs[1]))
    v.panels[side]._on_path_entered()
    fv = win.tabs.currentWidget()
    assert [fv._root_a, fv._root_b] == [str(d) for d in dirs]
    assert _wait(lambda: fv._entries, 5)


def test_f5_takes_a_quoted_path_and_renames_the_tab(win, files):
    a, b, other = files
    v = _open(win, a, b)
    _type(v, a=f'"{other}"')
    v.refresh_btn.click()
    assert _wait(lambda: v._compared_paths == (other, b) and _compared(v), 5)
    _shown(v, other, b)
    i = win.tabs.indexOf(v)
    assert win.tabs.tabText(i) == "other.xlsx" and other in win.tabs.tabToolTip(i)
    v._staged[(1, 1)] = DIR_A2B
    v._save_staged("b")                                    # 적힌 경로와 비교한 파일이 같다
    assert _wait(lambda: _vals(b, "S")[1][1] == "a1" and not v._save_in_flight, 5)


@pytest.mark.parametrize("reading", [True, False])
def test_f5_with_both_boxes_empty(win, files, reading):
    a, b, _other = files
    v = win.open_file_compare(a, b) if reading else _open(win, a, b)
    _type(v, a="", b="")
    v.refresh_btn.click()
    _wait(lambda: False, 1.0)                              # 읽던 것이 늦게 끝나도 화면을 바꾸지 않는다
    assert not v._diff_matrix and v.status.currentMessage() == "비교할 파일을 선택하세요."
    assert v.status.progress is None
    _enter(v, "a", a)
    assert _wait(lambda: v._preview_data["a"], 5)
    _enter(v, "b", b)
    assert _wait(lambda: _compared(v), 5)


# ── 3파일 ───────────────────────────────────────────────────────────────────────

def _three(win, files):
    v = win.open_merge3(files[0], files[1], files[2])
    assert _wait(lambda: _compared3(v))
    return v


def test_three_way_no_while_saving(win, files, ask, tmp_path):
    from excelmerge.diff3_engine import SRC_LEFT
    v = _three(win, files)
    new = _xlsx(tmp_path / "new.xlsx", {"S": A})
    v._staged[(1, 1)] = SRC_LEFT
    v._save()
    ask.until = lambda: not v._save_in_flight
    _enter(v, "b", new)
    assert v.panel_b.path_edit.text() == files[1] and v._matrix and v._merged


def test_three_way_typing_after_a_new_file_is_taken_while_saving(win, files, ask, tmp_path):
    from excelmerge.diff3_engine import SRC_LEFT
    v = _three(win, files)
    new = _xlsx(tmp_path / "new.xlsx", {"S": A})
    v._staged[(1, 1)] = SRC_LEFT
    v._save()
    ask.answer = True
    role = next(r for r, p in v.panels.items() if p is v.panel_b)
    _enter(v, role, new)
    v.panel_b.path_edit.setText("C:/typ")
    assert _wait(lambda: not v._save_in_flight and _compared3(v), 5)
    assert v.paths() == (files[0], new, files[2])


def test_three_way_f5_opens_the_typed_path(win, files, tmp_path):
    v = _three(win, files)
    new = _xlsx(tmp_path / "new.xlsx", {"S": A})
    v.panel_b.path_edit.setText(new)
    v.refresh_btn.click()
    assert _wait(lambda: v.paths()[1] == new and _compared3(v))


def test_three_way_typed_paths_open_with_one_enter(win, files):
    v = win.open_merge3("", "", "")
    for p, path in zip(v.panels.values(), files):
        p.path_edit.setText(path)
    v.panel_b._on_path_entered()
    assert _wait(lambda: _compared3(v), 5)
    assert sorted(v.paths()) == sorted(files) and not win.seen


def test_three_way_a_typed_path_opens_with_another_box(win, files, tmp_path):
    v = _three(win, files)
    new, mid = _xlsx(tmp_path / "new.xlsx", {"S": B}), _xlsx(tmp_path / "mid.xlsx", {"S": A})
    v.panels[_left(v)].path_edit.setText(new)
    v.panel_b.path_edit.setText(mid)
    v.panel_b._on_path_entered()
    assert _wait(lambda: v.paths() == (new, mid, files[2]) and _compared3(v), 5)


def _left(v):
    from excelmerge.diff3_view import ROLE_LEFT
    return ROLE_LEFT


@pytest.mark.parametrize("saving", [True, False])
def test_three_way_tab_title_follows_the_middle_file(win, files, ask, tmp_path, saving):
    from excelmerge.diff3_engine import SRC_LEFT
    v = _three(win, files)
    mid = _xlsx(tmp_path / "mid.xlsx", {"S": A})
    ask.answer = True
    if saving:
        v._staged[(1, 1)] = SRC_LEFT
        v._save()
        v.panel_b._on_file_dropped(mid)
    else:
        v.panel_b.path_edit.setText(mid)
        v.refresh_btn.click()
    assert _wait(lambda: v.paths()[1] == mid and _compared3(v), 5)
    assert win.tabs.tabText(win.tabs.indexOf(v)).startswith("mid.xlsx")


def test_three_way_a_refused_folder_does_not_block_saving(win, files, tmp_path):
    from excelmerge.diff3_engine import SRC_LEFT
    v = _three(win, files)
    p = v.panels[_left(v)]
    p.path_edit.setText(str(tmp_path))
    p._on_path_entered()
    assert p.path_edit.text() == files[0] and "폴더를 열 수 없습니다" in v.status.currentMessage()
    v._staged[(1, 1)] = SRC_LEFT
    v._save()
    assert v._save_in_flight and _wait(lambda: not v._save_in_flight)
    assert "저장 중단" not in [s[1] for s in win.seen]


def test_three_way_clearing_a_box_and_f5_while_comparing(win, files):
    v = _three(win, files)
    v.refresh_btn.click()
    assert v.status.progress is not None or v._loading
    assert _wait(lambda: v.status.progress is not None, 5)
    v.panel_b.path_edit.setText("")
    v.refresh_btn.click()
    _wait(lambda: False, 1.0)
    assert v.status.progress is None and "모두 선택하면" in v.status.currentMessage()


def test_three_way_the_cursor_in_the_find_box_does_not_move_to_a_path(win, files):
    v = _three(win, files)
    v.find_edit.setFocus()
    assert QApplication.focusWidget() is v.find_edit
    v.refresh_btn.click()
    assert _wait(lambda: _compared3(v) and v._matrix, 5)
    assert QApplication.focusWidget() is v.panel_b.table
