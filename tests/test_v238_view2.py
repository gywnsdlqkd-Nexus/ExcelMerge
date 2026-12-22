# -*- coding: utf-8 -*-
"""v238 2파일 화면 — 저장 전에 결과를 알린다.

· 신규 행만 골라 병합하면 다른 번호의 같은 TextID 가 두 줄이 되는데 아무 말 없이 저장됐다.
· 저장 중 Ctrl+Z 가 '병합 준비 취소' 라고 말했지만 파일에는 그대로 저장됐다.
· 수식이 값으로, 값이 빈칸으로 덮이는 것 · 새 행이 시트 끝에 붙는 것을 알 수 없었다.
· 읽기 전용(P4V 체크아웃 전) 파일은 저장을 눌러 봐야 알았고, 창에는 이유가 없었다.
"""
import os
import stat
import time

import openpyxl
import pytest
from PyQt5.QtCore import QItemSelection, QItemSelectionModel, Qt
from PyQt5.QtWidgets import QApplication, QMessageBox

from excelmerge import merge_notes as mn
from excelmerge.constants import DIR_A2B, DIR_B2A
from excelmerge.diff_view import _file_stat

HD = ["UniqueID", "TextID", "ko"]


def _xlsx(path, sheets):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, rows in sheets.items():
        ws = wb.create_sheet(name)
        for r in rows:
            ws.append(r)
    wb.save(str(path))
    return str(path)


def _rows(path, sheet="S"):
    wb = openpyxl.load_workbook(path)
    out = [list(r) for r in wb[sheet].iter_rows(values_only=True)]
    wb.close()
    return out


def _wait(pred, timeout=20.0):
    app = QApplication.instance()
    end = time.time() + timeout
    while time.time() < end:
        app.processEvents()
        if pred():
            return True
        time.sleep(0.01)
    return bool(pred())


class _Dialogs:
    """알림·질문 창을 띄우지 않고 적는다. question 의 답은 yes, 묻는 순간 할 일은 on_question."""

    def __init__(self, monkeypatch):
        self.log = []
        self.yes = True
        self.on_question = None
        for kind in ("information", "warning", "critical"):
            monkeypatch.setattr(QMessageBox, kind, staticmethod(
                lambda p, t, m, *a, _k=kind, **k: self.log.append((_k, t, m)) or QMessageBox.Ok))

        def ask(p, t, m, *a, **k):
            self.log.append(("question", t, m))
            assert a[-1] == QMessageBox.No, "기본 답은 아니요여야 한다"
            if self.on_question:
                self.on_question()
            return QMessageBox.Yes if self.yes else QMessageBox.No
        monkeypatch.setattr(QMessageBox, "question", staticmethod(ask))

    def of(self, title):
        return [m for _k, t, m in self.log if t == title]


@pytest.fixture
def dialogs(monkeypatch):
    return _Dialogs(monkeypatch)


@pytest.fixture
def win(qapp, dialogs):
    from excelmerge.main_window import MainWindow
    w = MainWindow()
    w.show()
    yield w
    w.close()
    w.deleteLater()
    qapp.processEvents()


def _open(win, a, b):
    view = win.open_file_compare(a, b)
    assert _wait(lambda: view._diff_matrix and view.status.currentMessage().startswith("비교 완료"))
    return view


def _select(view, cells):
    t = view.panel_a.table
    s = QItemSelection()
    for r, c in cells:
        s.select(t.model().index(r, c), t.model().index(r, c))
    t.selectionModel().select(s, QItemSelectionModel.ClearAndSelect)


def _row(view, key):
    return next(r for r, row in enumerate(view._diff_matrix) if key in row[0][1:])


def _stage(view, cells, direction):
    _select(view, cells)
    view._stage_selected(direction)


def _idle(view):
    assert _wait(lambda: not view._saving_now()
                 and not getattr(view, "_save_in_flight", False)
                 and view._post_save_carry is None
                 and view.status.currentMessage().startswith(("비교 완료", "저장하지"))), \
        view.status.currentMessage()


# ── 겹치는 ID ───────────────────────────────────────────────────────────────

A1 = [HD, ["1", "T_A", "가"], ["2", "T_B", "나"]]
B1 = [HD, ["1", "T_A", "가"], ["9", "T_B", "나2"]]
ASK = "겹치는 ID 가 생깁니다"


def test_merging_only_the_new_row_asks_before_writing(win, dialogs, tmp_path):
    a, b = _xlsx(tmp_path / "a.xlsx", {"S": A1}), _xlsx(tmp_path / "b.xlsx", {"S": B1})
    v = _open(win, a, b)
    _stage(v, [(_row(v, "9"), 1)], DIR_B2A)
    before = dict(v._staged)
    dialogs.yes = False
    v._save_staged("a")
    _idle(v)
    assert len(dialogs.of(ASK)) == 1
    assert "[S] TextID 1개가 겹칩니다" in dialogs.of(ASK)[0] and "T_B" in dialogs.of(ASK)[0]
    assert v.status.currentMessage().startswith("저장하지 않음 — ")
    assert _rows(a) == A1 and v._staged == before and v.panel_a.save_btn.isEnabled()

    dialogs.yes = True
    v._save_staged("a")
    _idle(v)
    assert len(dialogs.of(ASK)) == 2, "한 번 저장에 한 번만 묻는다"
    assert _rows(a) == A1 + [["9", "T_B", "나2"]]
    assert dialogs.of("저장 완료")


def test_whole_merge_and_the_retry_after_ref_breaks_do_not_ask(win, dialogs, tmp_path):
    a, b = _xlsx(tmp_path / "a.xlsx", {"S": A1}), _xlsx(tmp_path / "b.xlsx", {"S": B1})
    v = _open(win, a, b)
    new, old = _row(v, "9"), _row(v, "2")
    _stage(v, [(new, 0)], DIR_B2A)
    v._save_staged("a", allow_ref_breaks=True)      # #REF! 질문에 '예' 한 뒤의 재호출
    _idle(v)
    assert not dialogs.of(ASK) and len(_rows(a)) == 4
    a2 = _xlsx(tmp_path / "a2.xlsx", {"S": A1})
    v = _open(win, a2, b)
    _stage(v, [(new, 0), (old, 0)], DIR_B2A)
    v._save_staged("a")
    _idle(v)
    assert not dialogs.of(ASK) and _rows(a2) == B1


def test_other_sheets_written_together_are_asked_in_one_question(win, dialogs, tmp_path):
    other = [["ID", "V"], ["1", "x"]], [["ID", "V"], ["1", "y"]]
    a = _xlsx(tmp_path / "a.xlsx", {"S": A1, "T": other[0], "U": A1})
    b = _xlsx(tmp_path / "b.xlsx", {"S": B1, "T": other[1], "U": B1})
    v = _open(win, a, b)
    for name in ("U", "T"):
        _stage(v, [(_row(v, "9"), 0)], DIR_B2A)          # S, 그다음 U
        v.sheet_tabs.setCurrentIndex(v._sheet_names.index(name))
        assert _wait(lambda: v._diff_matrix and v.status.currentMessage().startswith("비교 완료"))
    _stage(v, [(1, 1)], DIR_B2A)                         # T — 겹칠 것이 없는 시트
    dialogs.yes = False
    v._save_staged("a")
    assert len(dialogs.of(ASK)) == 1
    text = dialogs.of(ASK)[0]
    assert "[S] TextID 1개" in text and "[U] TextID 1개" in text and "[T]" not in text
    assert _rows(a) == A1 and set(v._sheet_cache) == {"S", "U"}, "다른 시트의 준비가 사라졌다"
    dialogs.yes = True
    v._save_staged("a")
    _idle(v)
    assert len(_rows(a, "S")) == len(_rows(a, "U")) == 4 and _rows(a, "T") == other[1]


def test_guards_run_again_after_the_question(win, dialogs, tmp_path):
    """질문 창이 떠 있는 동안 파일이 바뀌면(P4 sync 등) '예' 라고 해도 옛 행 번호로 쓰지 않는다."""
    a, b = _xlsx(tmp_path / "a.xlsx", {"S": A1}), _xlsx(tmp_path / "b.xlsx", {"S": B1})
    v = _open(win, a, b)
    _stage(v, [(_row(v, "9"), 0)], DIR_B2A)
    moved = [HD, ["0", "T_0", "새"]] + A1[1:]
    dialogs.on_question = lambda: _xlsx(a, {"S": moved})
    v._save_staged("a")
    _wait(lambda: False, 0.3)
    assert _rows(a) == moved and dialogs.of("저장하지 않음") and v._staged

    dialogs.on_question = lambda: setattr(v, "_closing", True)
    v._compared_stats = (_file_stat(a), _file_stat(b))   # 파일은 그대로 — 닫는 중인 것만 본다
    v._save_staged("a")
    v._closing = False
    _wait(lambda: False, 0.3)
    assert _rows(a) == moved, "닫는 중인 화면이 저장을 시작했다"


# ── 저장 중 ─────────────────────────────────────────────────────────────────

def test_decisions_are_refused_while_saving(win, dialogs, tmp_path):
    n = 300
    a = _xlsx(tmp_path / "a.xlsx", {"S": [["ID", "V"]] + [[str(i), "a"] for i in range(n)]})
    b = _xlsx(tmp_path / "b.xlsx", {"S": [["ID", "V"]] + [[str(i), "b"] for i in range(n)]})
    v = _open(win, a, b)
    _stage(v, [(r, 1) for r in range(1, n)], DIR_A2B)
    before, undo = dict(v._staged), len(v._undo_stack)
    v._save_staged("b")
    assert v._saving_now()
    for act in (v._undo, v._unstage_selected, lambda: v._stage_selected(DIR_B2A)):
        _select(v, [(1, 1), (n, 1)])
        act()
        assert v._staged == before and len(v._undo_stack) == undo
        assert v.status.currentMessage() == "저장하는 중입니다 — 끝난 뒤에 하세요."
        assert not v.status._bar.isHidden(), "안내가 저장 진행 막대를 껐다"
    _idle(v)
    assert v.status._bar.isHidden()
    assert [r[1] for r in _rows(b)[1:]] == ["a"] * (n - 1) + ["b"]


def test_the_refusal_is_cleared_with_the_save_when_the_tab_is_closing(win, tmp_path, dialogs):
    """탭을 닫으며 저장이 끝나면 '저장하는 중입니다' 가 다른 탭의 상태바에 남지 않는다."""
    a, b = _xlsx(tmp_path / "a.xlsx", {"S": A1}), _xlsx(tmp_path / "b.xlsx", {"S": B1})
    v = _open(win, a, b)
    _stage(v, [(_row(v, "2"), 0)], DIR_B2A)
    v._save_staged("a")
    v._undo()
    v._closing = True
    assert _wait(lambda: not v._save_in_flight)
    assert v.status.currentMessage() == ""
    v._closing = False


# ── 덮이는 수식 · 빈칸 · 끝에 붙는 새 행 ────────────────────────────────────────

def _effects_pair(tmp_path, extra=False):
    a = {"S": [["ID", "V", "W"], ["1", "=1+1", "keep"], ["3", "c", "c"], ["4", "=2+2", "d"]]}
    b = {"S": [["ID", "V", "W"], ["1", "20", None], ["2", "n", "n"], ["3", "c", "c"], ["4", "40", "d"]]}
    if extra:
        a["T"], b["T"] = a["S"], b["S"]
    return _xlsx(tmp_path / "a.xlsx", a), _xlsx(tmp_path / "b.xlsx", b)


def test_staging_and_saving_say_what_gets_overwritten(win, dialogs, tmp_path):
    a, b = _effects_pair(tmp_path)
    v = _open(win, a, b)
    assert v._formula_flags == {"a": None, "b": None}
    cells = [(_row(v, "1"), 1), (_row(v, "1"), 2), (_row(v, "2"), 0)]
    _select(v, cells)
    assert v._formula_flags["a"] is None
    v._stage_selected(DIR_B2A)                       # 플래그가 오기 전
    msg = v.status.currentMessage()
    assert msg.startswith("병합 준비 완료 — 5개 셀 대기 중") and "수식" not in msg
    assert "값이 있던 1칸이 빈칸이나 오류 값(#N/A 등)이 됨" in msg and "새 행 1개는" in msg
    assert _wait(lambda: v._formula_flags["a"] is not None)
    assert v._formula_flags == {"a": {(1, 1), (3, 1)}, "b": set()}
    msg = v.status.currentMessage()                  # 플래그가 오면 같은 안내를 고쳐 쓴다
    assert "수식 1칸이 값으로 바뀜 · 값이 있던 1칸이 빈칸이나 오류 값(#N/A 등)이 됨 · 새 행 1개는" in msg
    assert msg.startswith("병합 준비 완료 — 5개 셀 대기 중") and "'저장'을 클릭" in msg

    _stage(v, [(_row(v, "4"), 1)], DIR_B2A)          # 숫자는 준비 전체 기준
    assert "수식 2칸이 값으로 바뀜" in v.status.currentMessage()
    v._undo()
    assert "수식 1칸이 값으로 바뀜" in v.status.currentMessage()
    v._save_staged("a")
    _idle(v)
    assert _rows(a) == [["ID", "V", "W"], ["1", "20", None], ["3", "c", "c"], ["4", "=2+2", "d"],
                        ["2", "n", "n"]], "안내한 대로 저장되지 않았다"
    done = dialogs.of("저장 완료")[0]
    assert done.startswith("5개 셀이 파일에 저장됐습니다.\n")
    assert "수식 1칸이 값으로 바뀜 · 값이 있던 1칸이 빈칸이나 오류 값(#N/A 등)이 됨 · 새 행 1개는" in done


def test_both_directions_are_added_up(win, tmp_path):
    a = _xlsx(tmp_path / "a.xlsx", {"S": [["ID", "V"], ["1", "=1+1"], ["2", "a"]]})
    b = _xlsx(tmp_path / "b.xlsx", {"S": [["ID", "V"], ["1", "b"], ["2", "=2+2"]]})
    v = _open(win, a, b)
    _stage(v, [(1, 1)], DIR_B2A)
    assert _wait(lambda: v._formula_flags["a"] is not None)
    _stage(v, [(2, 1)], DIR_A2B)
    assert "수식 2칸이 값으로 바뀜" in v.status.currentMessage()


def test_late_flags_do_not_cover_another_message(win, tmp_path):
    a, b = _effects_pair(tmp_path)
    v = _open(win, a, b)
    _stage(v, [(1, 1)], DIR_B2A)
    v.status.showMessage("다른 안내")
    assert _wait(lambda: v._formula_flags["a"] is not None)
    assert v.status.currentMessage() == "다른 안내"


def test_the_saved_message_includes_other_sheets_and_their_flags(win, dialogs, tmp_path):
    a, b = _effects_pair(tmp_path, extra=True)
    v = _open(win, a, b)
    _stage(v, [(1, 1)], DIR_B2A)
    assert _wait(lambda: v._formula_flags["a"] is not None)
    v.sheet_tabs.setCurrentIndex(1)
    assert _wait(lambda: v._diff_matrix and v.status.currentMessage().startswith("비교 완료"))
    _stage(v, [(_row(v, "2"), 0), (1, 2)], DIR_B2A)
    assert _wait(lambda: v._formula_flags["a"] is not None)
    assert "수식" not in v.status.currentMessage()
    v._save_staged("a")
    _idle(v)
    done = dialogs.of("저장 완료")[0]
    assert "수식 1칸이 값으로 바뀜 · 값이 있던 1칸이 빈칸이나 오류 값(#N/A 등)이 됨 · 새 행 1개는" in done


def test_a_sheet_left_and_reopened_keeps_its_flags(win, tmp_path):
    a, b = _effects_pair(tmp_path, extra=True)
    v = _open(win, a, b)
    _stage(v, [(1, 1)], DIR_B2A)
    assert _wait(lambda: v._formula_flags["a"] is not None)
    v.sheet_tabs.setCurrentIndex(1)
    assert _wait(lambda: v._diff_matrix and v.status.currentMessage().startswith("비교 완료"))
    assert v._formula_flags["a"] is None
    v.sheet_tabs.setCurrentIndex(0)
    assert v._formula_flags["a"] == {(1, 1), (3, 1)}
    assert v.panel_a.table.model()._formula_flags == {(1, 1), (3, 1)}


# ── 읽기 전용 ───────────────────────────────────────────────────────────────

@pytest.fixture
def read_only():
    done = []

    def set_ro(path, on=True):
        os.chmod(path, stat.S_IREAD if on else stat.S_IREAD | stat.S_IWRITE)
        done.append(path)
    yield set_ro
    for p in done:
        if os.path.exists(p):
            os.chmod(p, stat.S_IREAD | stat.S_IWRITE)


def _ro(v):
    return tuple(not p.read_only_label.isHidden() for p in (v.panel_a, v.panel_b))


def test_read_only_is_shown_on_open_and_follows_the_file(win, dialogs, tmp_path, read_only):
    a, b = _xlsx(tmp_path / "a.xlsx", {"S": A1}), _xlsx(tmp_path / "b.xlsx", {"S": B1})
    read_only(b)
    v = _open(win, a, b)
    assert _ro(v) == (False, True)
    assert mn.READ_ONLY_HINT in v.panel_b.save_btn.toolTip()
    assert v.panel_a.save_btn.toolTip() == "파일 저장"
    QApplication.instance().processEvents()
    tops = [p.table.mapTo(v, p.table.rect().topLeft()).y() for p in (v.panel_a, v.panel_b)]
    assert tops[0] == tops[1], "한쪽만 읽기 전용이면 좌우 표의 행이 어긋난다"

    _stage(v, [(_row(v, "2"), 0)], DIR_A2B)              # 준비는 막지 않는다
    assert v._staged and mn.READ_ONLY_HINT in v.panel_b.save_btn.toolTip()
    v._save_staged("b")
    text = dialogs.of("저장할 수 없음")[0]
    assert b in text and mn.READ_ONLY_HINT in text and "B 파일" in text

    read_only(b, False)                                  # P4V 에서 체크아웃하고 돌아왔다
    QApplication.instance().applicationStateChanged.emit(Qt.ApplicationInactive)
    assert _ro(v) == (False, True)
    QApplication.instance().applicationStateChanged.emit(Qt.ApplicationActive)
    assert _ro(v) == (False, False) and v.panel_b.save_btn.toolTip() == "파일 저장"

    read_only(a)
    v._staged.clear()
    v._run_refresh()                                     # F5
    assert _ro(v) == (True, False)


def test_tab_change_refreshes_only_the_shown_tab(win, tmp_path, read_only):
    a, b = _xlsx(tmp_path / "a.xlsx", {"S": A1}), _xlsx(tmp_path / "b.xlsx", {"S": B1})
    v = _open(win, a, b)
    win._new_tab()
    read_only(a)
    QApplication.instance().applicationStateChanged.emit(Qt.ApplicationActive)
    assert _ro(v) == (False, False)                      # 보이지 않는 탭은 건드리지 않는다
    win.tabs.setCurrentWidget(v)
    assert _ro(v) == (True, False)


def test_preview_of_one_file_and_the_first_block_after_open(win, dialogs, tmp_path, read_only):
    a, b = _xlsx(tmp_path / "a.xlsx", {"S": A1}), _xlsx(tmp_path / "b.xlsx", {"S": B1})
    read_only(a)
    v = win.open_file_compare(a, "")
    assert _wait(lambda: v.status.currentMessage().startswith("A 파일 로드 완료"))
    assert _ro(v) == (True, False) and mn.READ_ONLY_HINT in v.panel_a.save_btn.toolTip()
    v.panel_b.set_path(b)
    v.panel_b.file_loaded.emit(b)
    assert _wait(lambda: v._diff_matrix and v.status.currentMessage().startswith("비교 완료"))
    assert _ro(v) == (True, False)
    # 비교한 뒤에 읽기 전용이 됐다 — 저장이 막히는 그 순간 표시도 맞춘다
    _stage(v, [(_row(v, "2"), 0)], DIR_A2B)
    read_only(b)
    v._save_staged("b")
    assert dialogs.of("저장할 수 없음") and _ro(v) == (True, True)


def test_activation_stats_each_file_once(win, tmp_path, monkeypatch):
    """네트워크 경로에서 창을 오갈 때마다 멈추지 않게 — 파일마다 상태를 한 번만 묻는다."""
    a, b = _xlsx(tmp_path / "a.xlsx", {"S": A1}), _xlsx(tmp_path / "b.xlsx", {"S": B1})
    v = _open(win, a, b)
    seen, real = [], os.stat

    def counted(p, *args, **kw):
        if str(p) in (a, b):
            seen.append(str(p))
        return real(p, *args, **kw)
    monkeypatch.setattr(os, "stat", counted)
    monkeypatch.setattr(os.path, "isfile", lambda p: bool(counted(p)))
    QApplication.instance().applicationStateChanged.emit(Qt.ApplicationActive)
    monkeypatch.undo()
    assert sorted(seen) == sorted([a, b])


# ── 판정 규칙(merge_notes) ─────────────────────────────────────────────────

def _find(a, b, pairs, rows, key_col=0):
    w = len(a[0])
    m = [[("x", a[i][c] if i is not None else "", b[j][c] if j is not None else "")
          for c in range(w)] for i, j in pairs]
    st = {(r, c): DIR_B2A for r in rows for c in range(w)}
    return mn.find_new_duplicates(m, pairs, None, st, mn.layout2(DIR_B2A), 0, key_col)


def test_note_columns_and_display_text_are_not_reported_next_to_an_id():
    n = 30
    a = [["Key", "TextID", "ko", "#note"]] + [[f"k{i}", f"T{i}", f"글{i}", f"메모{i}"] for i in range(n)]
    b = a[:-1] + [["new"] + a[-1][1:]]
    pairs = [(i, i) for i in range(n)] + [(n, None), (None, n)]
    assert [d.column for d in _find(a, b, pairs, [n + 1])] == ["TextID"]
    for row in b[1:] + a[-1:]:
        row[1] = "same"                                  # TextID 가 원래 겹치면 남는 것은 글뿐
    assert [d.column for d in _find(a, b, pairs, [n + 1])] == ["ko"]


def test_a_stray_blank_id_does_not_silence_the_check():
    n = 200
    a = [["Key", "TextID"]] + [[f"k{i}", f"T{i}"] for i in range(n)]
    a[5][1] = ""
    b = a[:-1] + [["new", f"T{n - 1}"]]
    pairs = [(i, i) for i in range(n)] + [(n, None), (None, n)]
    assert [(d.column, d.count) for d in _find(a, b, pairs, [n + 1])] == [("TextID", 1)]
    for i in range(1, 20):
        a[i][1] = b[i][1] = ""                           # 빈칸이 많은 열은 ID 열이 아니다
    assert _find(a, b, pairs, [n + 1]) == []


def test_row_order_mode_names_rows_by_number():
    pairs = [(0, 0), (1, 1), (2, 2)]
    a = [HD, ["1", "T_A", "가"], ["2", "T_B", "나"]]
    b = [HD, ["1", "T_B", "가"], ["2", "T_A", "나"]]
    d = _find(a, b, pairs, [1], key_col=-1)
    assert d[0].examples == [("T_B", "2행", "3행")]


def test_a_new_row_after_only_removed_rows_is_not_misplaced():
    lay = mn.layout2(DIR_B2A)
    meta = [(0, 0), (1, 1), (None, 2), (2, None)]
    st = {(2, 0): DIR_B2A}
    assert mn.misplaced_new_rows(meta, st, lay) == 1
    st[(3, 0)] = DIR_B2A                                 # 뒤에 보이던 행을 함께 지우면 자리가 맞는다
    assert mn.misplaced_new_rows(meta, st, lay) == 0


def test_long_values_are_shortened_in_the_question():
    text = mn.duplicates_text([("S", [mn.Duplicate("ko", 1, [("가\n나" + "다" * 500, "1", "9")])])])
    assert "가 나다" in text and max(map(len, text.splitlines())) < 100


def test_a_closed_window_ignores_the_activation_signal(qapp, dialogs):
    from PyQt5 import sip
    from PyQt5.QtCore import QEvent
    from excelmerge.main_window import MainWindow
    w = MainWindow()
    w.close()
    w.deleteLater()
    qapp.sendPostedEvents(w, QEvent.DeferredDelete)
    assert sip.isdeleted(w)
    qapp.applicationStateChanged.emit(Qt.ApplicationActive)      # 예외가 새면 conftest 가 실패시킨다
