# -*- coding: utf-8 -*-
"""v243 — 2파일 화면의 '수식 포함': 켜면 수식만 다른 셀도 병합하고 수식째 저장한다. 끄면 v242 와 같다. 합성 데이터만 쓴다."""
import os
import re
import threading
import zipfile

import pytest
from PyQt5.QtCore import Qt
from PyQt5.QtTest import QTest
from PyQt5.QtWidgets import QApplication, QMessageBox

from excelmerge import value_notes as vn
from excelmerge import workers
from excelmerge.compare_toolbar import FORMULA_TIP2
from excelmerge.constants import DIR_A2B, DIR_B2A
from excelmerge.theme import DIFF_COLORS
from excelmerge.xlsx_writer import _find_sheet_path_by_name
from test_v240_nav import _key, _pick, _wait, win  # noqa: F401  win 은 fixture
from test_v240_notes import F, _book
from test_v240_noteview import TIP, _look, _mixed, _open2, _parts, _ready, _rooms, _shown, _stage

OLD_REFUSAL = "선택한 셀 중 변경된 셀이 없습니다."


@pytest.fixture
def box(win, monkeypatch):  # noqa: F811
    """뜬 창 [(제목, 내용)] — box.answer 로 질문에 답한다."""
    class Box(list):
        answer = QMessageBox.Yes
    found = Box()
    for k in ("information", "warning", "critical", "question"):
        def show(_parent, title, text="", *a, k=k, **kw):
            found.append((title, text))
            return found.answer if k == "question" else QMessageBox.Ok
        monkeypatch.setattr(QMessageBox, k, staticmethod(show))
    return found


@pytest.fixture
def jobs(monkeypatch):
    """저장 워커가 받은 with_formulas 들."""
    seen, real = [], workers.StagedMergeWorker.__init__

    def init(self, *a, with_formulas, **kw):
        seen.append(with_formulas)
        real(self, *a, with_formulas=with_formulas, **kw)
    monkeypatch.setattr(workers.StagedMergeWorker, "__init__", init)
    return seen


def _paths(tmp_path):
    return str(tmp_path / "a.xlsx"), str(tmp_path / "b.xlsx")


def _on(v, on=True):
    v.formula_btn.setChecked(on)
    QApplication.processEvents()


def _cell(path, ref, sheet="Plan"):
    """파일에 적힌 셀 → (수식 또는 None, 값 또는 None)."""
    with zipfile.ZipFile(path) as z:
        xml = z.read(_find_sheet_path_by_name(z, sheet)).decode("utf-8")
    cell = re.search(r'<c r="%s"(?:[^>]*/>|.*?</c>)' % ref, xml, re.S)
    if cell is None:
        return None, None
    f, value = (re.search(p, cell.group(), re.S) for p in (r"<f[^>]*>([^<]*)</f>", r"<v>([^<]*)</v>"))
    return f and f.group(1), value and value.group(1)


def _save(v, box, side="b", title="저장 완료"):
    """저장하고 다시 비교한 뒤의 확인까지 기다린다 → 완료 창의 내용."""
    n = len(box)
    v._save_staged(side)
    assert _wait(lambda: any(t == title for t, _m in box[n:])), box[n:]
    assert _wait(lambda: v._notes is not None and v._notes_worker is None)
    return next(m for t, m in box[n:] if t == title)


def _goto(v, name):
    if v._current_sheet == name:
        return
    v.sheet_tabs.setCurrentIndex(v._sheet_names.index(name))
    assert _wait(lambda: v._current_sheet == name and _ready(v)())


def _staged_parts(v):
    """준비 안내 — 수식 위치는 셀을 처음 고를 때 뒤에서 읽고 문구를 고쳐 적는다."""
    assert _wait(lambda: None not in v._formula_flags.values())
    return _parts(v)


def _kind(v, r, c):
    return v.panel_a.table.model().cell_kind(r, c)


# ── 꺼짐 ─────────────────────────────────────────────────────────────────────

def test_off_is_the_way_it_was(win, box, jobs, tmp_path):  # noqa: F811
    v = _open2(win, tmp_path, _rooms(), _mixed((3, 5), Z6=5))
    b = _paths(tmp_path)[1]
    btn = v.formula_btn
    assert btn.isEnabled() and not btn.isChecked() and btn.focusPolicy() == Qt.NoFocus and btn.height() == 36
    assert (btn.text(), btn.toolTip()) == ("수식 포함", FORMULA_TIP2)
    before = _shown(v), _look(v, 3, 2), v._value_note, _kind(v, 3, 2)
    assert before == ([6], (DIFF_COLORS["noted"], TIP + "\nA: =B4*2\nB: =B4+B4"), "  | 값 외 차이: 수식 2개", "same")
    _on(v)
    _on(v, False)
    assert (_shown(v), _look(v, 3, 2), v._value_note, _kind(v, 3, 2)) == before, "켰다 끄면 처음과 같다"
    _stage(v, [(3, 2)])
    assert v._staged == {} and box.pop() == ("알림", OLD_REFUSAL)
    v.panel_a.table.setFocus()
    v.status.showMessage("그대로")
    QTest.keyClick(v.panel_a.table, Qt.Key_Right, Qt.AltModifier)
    assert v._staged == {} and not box and v.status.currentMessage() == "그대로"
    _stage(v, [(6, 1)])
    assert v.status.currentMessage() == "병합 준비: 셀 1개  | [저장]을 클릭하면 파일에 반영됩니다."
    text = _save(v, box)
    assert jobs == [None] and text.startswith("셀 1개를 저장했습니다.") and "수식으로 저장" not in text
    assert _cell(b, "B7") == (None, "106") and _cell(b, "C4") == ("B4+B4", "206")


def test_only_books_can_be_merged_with_formulas(win, tmp_path):  # noqa: F811
    v = _open2(win, tmp_path, _rooms(), _mixed((3,)))
    _on(v)
    for n, text in (("a.csv", "K,V\n1,2\n"), ("b.csv", "K,V\n1,3\n")):
        (tmp_path / n).write_text(text)
    w = win.open_file_compare(str(tmp_path / "a.csv"), str(tmp_path / "b.csv"))
    assert _wait(lambda: w.status.currentMessage().startswith("비교 완료"))
    assert not w.formula_btn.isEnabled() and not w.formula_btn.isChecked(), "탭마다 따로다"
    v.panel_b.set_path(str(tmp_path / "b.csv"))
    assert v.formula_btn.isChecked() and not v._with_formulas(), "켜져 있어도 형식이 다르면 유효하지 않다"


# ── 켜짐 ─────────────────────────────────────────────────────────────────────

def test_on_shows_formula_cells_as_changes(win, tmp_path):  # noqa: F811
    v = _open2(win, tmp_path, _rooms(), _mixed((3, 4, 9), Z6=5))
    counts, tab = v._change_counts(), v.sheet_tabs.changed_indices()
    _on(v)
    assert _parts(v) == ["수식 포함: 켜짐", "병합할 수 있는 수식 차이: 셀 3개"]
    assert _shown(v) == [3, 4, 6, 9] and _kind(v, 3, 2) == "changed" and _kind(v, 5, 2) == "same"
    bg, tip = _look(v, 3, 2)
    assert bg == DIFF_COLORS["noted"] and tip == "수식이 다릅니다. 수식을 병합할 수 있습니다.\nA: =B4*2\nB: =B4+B4"
    assert (v._change_counts(), v.sheet_tabs.changed_indices()) == (counts, tab), "변경 수는 값으로만 센다"
    seen = [_key(v, "Alt+Down") for _ in range(4)]
    assert seen == ["변경 1/3: 수식  | A: =B4*2  | B: =B4+B4", "변경 2/3",
                    "변경 3/3: 수식  | A: =B10*2  | B: =B10+B10", "마지막 변경 셀입니다."]
    assert _key(v, "Alt+Up") == "변경 2/3"
    v._on_columns_exclude_set([2], True)
    assert _shown(v) == [6] and _kind(v, 3, 2) == "changed", "제외한 열도 골라서 병합할 수 있다"
    v._on_columns_exclude_set([2], False)
    _on(v, False)
    assert v.status.currentMessage() == "수식 포함: 꺼짐" and _shown(v) == [6]


def test_merge_formulas_and_save(win, box, jobs, tmp_path):  # noqa: F811
    v = _open2(win, tmp_path, _rooms(), _mixed((3, 5, 9), Z6=5))
    b = _paths(tmp_path)[1]
    _on(v)
    table = v.panel_a.table
    _pick(table, [(3, 2), (5, 2), (6, 1), (6, 2)])
    table.setFocus()
    QTest.keyClick(table, Qt.Key_Right, Qt.AltModifier)
    assert v._staged == {(3, 2): DIR_A2B, (5, 2): DIR_A2B, (6, 1): DIR_A2B}, "수식이 같은 셀은 준비하지 않는다"
    assert _staged_parts(v) == ["병합 준비: 셀 3개", "수식 포함: 수식 2개", "[저장]을 클릭하면 파일에 반영됩니다."]
    text = _save(v, box)
    assert text.split("\n")[:2] == ["셀 3개를 저장했습니다.", "수식으로 저장: 셀 2개"] and "값으로" not in text
    assert jobs == [{"Plan": 0}]
    assert [_cell(b, r)[0] for r in ("C4", "C6", "C7", "C10")] == ["B4*2", "B6*2", "B7*2", "B10+B10"]
    assert _cell(b, "B7") == (None, "106")
    assert v._merged_cells == {(3, 2), (5, 2), (6, 1)} and not v._staged
    assert v.formula_btn.isChecked() and v.formula_btn.isEnabled() and v._formula_only == {(9, 2)}
    assert _shown(v) == [3, 5, 6, 9]
    v._run_refresh()
    assert _wait(_ready(v)) and _shown(v) == [9] and _kind(v, 9, 2) == "changed", "새로고침해도 켜져 있다"


def test_changed_values_keep_their_formulas(win, box, tmp_path):  # noqa: F811
    """값이 다른 셀도 수식째 들어간다 — 받는 파일의 행이 밀려 있으면 참조를 맞춘다."""
    a, b = _rooms(), _rooms()
    a[4][2] = F("B5*3", 312)
    b.insert(2, ["neu", 1, 2])
    v = _open2(win, tmp_path, a, b)
    r = next(i for i, m in enumerate(v._diff_row_meta) if m[0] == 4)
    _on(v)
    _stage(v, [(r, 2)])
    assert _staged_parts(v)[1:] == ["수식 포함: 수식 1개", "[저장]을 클릭하면 파일에 반영됩니다."], "받는 수식이 값으로 바뀐다고 말하지 않는다"
    _save(v, box)
    assert _cell(_paths(tmp_path)[1], "C6") == ("B6*3", "312")


def test_cells_of_a_shared_formula(win, box, tmp_path):  # noqa: F811
    """공유 수식의 첫 셀이 아닌 셀은 파일에 본문이 없다 — 그래도 그 셀의 수식으로 병합한다."""
    a = _rooms()
    a[3][2] = F("B4*2", 206, ' t="shared" ref="C4:C6" si="0"')
    for r in (4, 5):
        a[r][2] = F("", a[r][2].value, ' t="shared" si="0"')
    v = _open2(win, tmp_path, a, _mixed((5,)))
    _on(v)
    assert v._formula_only == {(5, 2)}
    _stage(v, [(5, 2)])
    _save(v, box)
    assert _cell(_paths(tmp_path)[1], "C6") == ("B6*2", "210")


def test_a_formula_goes_only_where_it_comes_from(win, box, tmp_path):  # noqa: F811
    a = _rooms()
    a[3][2] = 206                                  # A 는 상수, B 는 수식
    v = _open2(win, tmp_path, a, _rooms())
    _on(v)
    _stage(v, [(3, 2)])
    assert not v._staged and box.pop() == ("알림", "A 파일의 셀에 병합할 수 있는 수식이 없습니다.")
    _stage(v, [(3, 2)], DIR_B2A)
    assert v._staged == {(3, 2): DIR_B2A}
    _save(v, box, "a")
    assert _cell(_paths(tmp_path)[0], "C4") == ("B4*2", "206")


def test_undo(win, tmp_path):  # noqa: F811
    v = _open2(win, tmp_path, _rooms(), _mixed((3, 5)))
    _on(v)
    _stage(v, [(3, 2)])
    _pick(v.panel_a.table, [(3, 2)])
    v._unstage_selected()
    assert v._staged == {}
    v._undo()
    assert v._staged == {(3, 2): DIR_A2B}
    v._undo()
    assert v._staged == {} and not v.panel_b.save_btn.isEnabled()


# ── 끄기 ─────────────────────────────────────────────────────────────────────

def _two():
    return ({"P": _rooms(), "Q": _rooms("*3")},
            {"P": _mixed((3, 5), Z6=5), "Q": _mixed((2, 4), "*(1+2)")})


def test_turning_off_releases_every_formula_only_cell(win, box, tmp_path):  # noqa: F811
    v = _open2(win, tmp_path, *_two())
    _on(v)
    _goto(v, "P")
    _stage(v, [(3, 2), (6, 1)])
    _goto(v, "Q")
    _stage(v, [(2, 2)])
    _stage(v, [(4, 2)], DIR_B2A)
    assert v.pending_cells() == 4 and v.panel_a.save_btn.isEnabled()
    _on(v, False)
    assert _parts(v) == ["수식 포함: 꺼짐", "수식만 다른 셀의 병합 준비 3개 해제됨"]
    assert v._staged == {} and not v.panel_a.save_btn.isEnabled()
    assert not {(2, 2), (4, 2)} & (v.panel_a._staged_display.keys() | v.panel_b._staged_display.keys())
    assert v._sheet_cache["P"]["staged"] == {(6, 1): DIR_A2B} and v.panel_b.save_btn.isEnabled()
    v._undo()
    assert v._staged == {}, "실행 취소로도 되살아나지 않는다"
    _goto(v, "P")
    v._undo()
    assert v._staged == {} and v.status.currentMessage().startswith("실행 취소: 병합 준비 1개 해제")
    _stage(v, [(6, 1)])
    _save(v, box)
    assert _cell(_paths(tmp_path)[1], "C4", "P") == ("B4+B4", "206")


def test_undo_of_a_replaced_formula_cell_after_turning_off(win, tmp_path):  # noqa: F811
    """방향을 바꿔 준비한 뒤 끄면, 되돌리기가 앞 방향의 수식 준비를 되살리지 않는다."""
    v = _open2(win, tmp_path, _rooms(), _mixed((3,), Z6=5))
    _on(v)
    _stage(v, [(3, 2), (6, 1)])
    _stage(v, [(3, 2), (6, 1)], DIR_B2A)
    _on(v, False)
    assert v._staged == {(6, 1): DIR_B2A}
    v._undo()
    assert v._staged == {(6, 1): DIR_A2B}
    v._undo()
    assert v._staged == {}


def test_turning_off_releases_what_waits_for_a_reopen(win, box, tmp_path):  # noqa: F811
    """함께 저장해 파일이 바뀐 시트의 남은 준비(_sheet_carry)도 푼다."""
    v = _open2(win, tmp_path, *_two())
    _on(v)
    _goto(v, "Q")
    _stage(v, [(2, 2)])
    _stage(v, [(4, 2)], DIR_B2A)
    _goto(v, "P")
    _stage(v, [(6, 1)])
    _save(v, box)
    assert v.pending_cells() == 1 and v._sheet_carry["Q"]["staged"]
    _on(v, False)
    assert "병합 준비 1개 해제됨" in v.status.currentMessage()
    assert v.pending_cells() == 0 and not v.panel_a.save_btn.isEnabled()


# ── 저장 ─────────────────────────────────────────────────────────────────────

def test_sheets_are_saved_together_and_the_other_side_waits(win, box, jobs, tmp_path):  # noqa: F811
    v = _open2(win, tmp_path, *_two())
    a, b = _paths(tmp_path)
    _on(v)
    _goto(v, "P")
    _stage(v, [(3, 2)])
    _stage(v, [(5, 2)], DIR_B2A)
    _goto(v, "Q")
    _stage(v, [(2, 2)])
    _stage(v, [(4, 2)], DIR_B2A)
    _goto(v, "P")
    assert v._staged == {(3, 2): DIR_A2B, (5, 2): DIR_B2A}
    text = _save(v, box)
    assert text.split("\n")[:2] == ["셀 2개를 저장했습니다.", "수식으로 저장: 셀 2개"]
    assert jobs == [{"P": 0, "Q": 0}]
    assert _cell(b, "C4", "P")[0] == "B4*2" and _cell(b, "C3", "Q")[0] == "B3*3"
    assert v._staged == {(5, 2): DIR_B2A} and v._merged_cells == {(3, 2)}, "반대 방향의 준비는 다시 비교해도 남는다"
    _goto(v, "Q")
    assert v._staged == {(4, 2): DIR_B2A} and v._merged_cells == {(2, 2)}
    _save(v, box, "a")
    assert _cell(a, "C6", "P")[0] == "B6+B6" and _cell(a, "C5", "Q")[0] == "B5*(1+2)"
    assert v.pending_cells() == 0


def test_header_row_of_each_sheet(win, box, jobs, tmp_path):  # noqa: F811
    """저장하는 시트마다 머리글 행을 알린다 — 키 없이(행 순서로) 비교한 시트에는 머리글이 따로 없다."""
    sheets = [{n: [["Bericht", "", ""], *rows] if n == "P" else rows for n, rows in book.items()}
              for book in ({"P": [], "Q": _rooms("*3")}, {"P": [], "Q": _mixed((2, 4), "*(1+2)")})]
    for book, marks in zip(sheets, ((), (3,))):
        rows = _rooms()
        for r in range(1, 12):
            rows[r][2] = F(("B%d+B%d" % (r + 2, r + 2)) if r in marks else "B%d*2" % (r + 2), rows[r][2].value)
        book["P"] = [["Bericht", "", ""], *rows]
    v = _open2(win, tmp_path, *sheets)
    _on(v)
    _goto(v, "P")
    if v._key_row != 1:
        v._on_key_row_changed(1)
        assert _wait(lambda: v._key_row == 1 and v._notes is not None)
    _stage(v, [(4, 2)])
    _goto(v, "Q")
    v._on_key_col_changed(-1)
    assert _wait(lambda: v._notes is not None)
    _stage(v, [(2, 2)])
    _save(v, box)
    b = _paths(tmp_path)[1]
    assert jobs == [{"Q": -1, "P": 1}]
    assert _cell(b, "C5", "P")[0] == "B5*2" and _cell(b, "C3", "Q")[0] == "B3*3"


def test_a_save_ends_the_way_it_began(win, box, tmp_path, monkeypatch):  # noqa: F811
    v = _open2(win, tmp_path, _rooms(), _mixed((3, 5)))
    go, real = threading.Event(), workers.StagedMergeWorker._write_with_formulas
    monkeypatch.setattr(workers.StagedMergeWorker, "_write_with_formulas",
                        lambda self, *a: (go.wait(20), real(self, *a))[1])
    _on(v)
    _stage(v, [(3, 2)])
    v._save_staged("b")
    try:
        assert not v.formula_btn.isEnabled()
        v._set_save_btn_state()
        _on(v, False)
        assert v.formula_btn.isChecked() and v._staged == {(3, 2): DIR_A2B}
        assert v.status.currentMessage() == "저장 중입니다. 완료된 후 다시 시도하세요."
    finally:
        go.set()
    assert _wait(lambda: any(t == "저장 완료" for t, _m in box))
    assert _wait(v.formula_btn.isEnabled) and _cell(_paths(tmp_path)[1], "C4")[0] == "B4*2"


def test_formulas_that_cannot_move(win, box, tmp_path):  # noqa: F811
    """값이 같으면 받는 셀을 그대로 두고, 값이 다르면 값으로 저장한다 — 그대로 둔 셀은 병합됨도 준비도 아니다."""
    a = _rooms()
    a[3][2], a[6][2] = F("B4*2+NOPE", 206), F("B7*2+NOPE", 999)
    v = _open2(win, tmp_path, {"P": a, "Q": a}, {"P": _mixed((5,)), "Q": _rooms()})
    b = _paths(tmp_path)[1]
    _on(v)
    _goto(v, "Q")
    _stage(v, [(3, 2)])
    _goto(v, "P")
    _stage(v, [(3, 2), (5, 2), (6, 2)])
    lines = _save(v, box).split("\n")
    assert lines[:4] == ["셀 2개를 저장했습니다.", "수식으로 저장: 셀 1개",
                         "값으로 저장된 수식: 셀 1개 (참조하는 이름이 없음 1개)", "  P!C7"]
    assert lines[4:6] == ["병합하지 않은 수식: 셀 2개 (참조하는 이름이 없음 2개)", "  P!C4, Q!C4"]
    assert (_cell(b, "C4", "P"), _cell(b, "C7", "P")) == (("B4*2", "206"), (None, "999"))
    assert v._merged_cells == {(5, 2), (6, 2)} and not v._staged
    _goto(v, "Q")
    assert not v._merged_cells and not v._staged and v.pending_cells() == 0


def test_nothing_could_be_saved(win, box, tmp_path):  # noqa: F811
    a = _rooms()
    a[3][2] = F("B4*2+NOPE", 206)
    v = _open2(win, tmp_path, a, _rooms())
    _on(v)
    _stage(v, [(3, 2)])
    text = _save(v, box)
    assert text.split("\n")[0] == "저장된 셀이 없습니다." and "병합하지 않은 수식: 셀 1개" in text
    assert _cell(_paths(tmp_path)[1], "C4")[0] == "B4*2" and not v._merged_cells and not v._staged


def test_a_new_row_with_an_empty_formula_is_counted(win, box, tmp_path):  # noqa: F811
    """새 행의 결과가 빈 수식은 준비에 없지만 함께 들어간다 — 완료 창의 두 수가 어긋나지 않는다."""
    a = _rooms() + [["neu", F("B2*1", 101), F('IF(B13>0,"","x")', "")]]
    v = _open2(win, tmp_path, a, _rooms())
    _on(v)
    _stage(v, [(12, 0)])
    lines = _save(v, box).split("\n")
    kept = int(re.match(r"수식으로 저장: 셀 (\d+)개", lines[1]).group(1))
    assert kept == 2 and int(re.match(r"셀 (\d+)개", lines[0]).group(1)) == 3, lines
    assert _cell(_paths(tmp_path)[1], "C13")[0] is not None


def test_a_formula_without_a_result_is_not_asked_about(win, box, tmp_path):  # noqa: F811
    """결과가 없는 수식은 빈 셀로 저장한다고 묻지만, 수식째 들어가면 물을 것이 없다."""
    a = _rooms()
    a[3][2] = F("B4*2", None)
    v = _open2(win, tmp_path, a, _rooms())
    _on(v)
    _stage(v, [(3, 2)])
    box.answer = QMessageBox.No
    _save(v, box)
    assert [t for t, _m in box] == ["저장 완료"] and _cell(_paths(tmp_path)[1], "C4")[0] == "B4*2"


def test_a_question_keeps_the_cells_until_the_answer(win, box, tmp_path):  # noqa: F811
    a, b = _rooms(), _mixed((3,))
    b[4] = ["Z4", 104, F("B6+203", 208)]           # 지울 행을 참조하는 수식
    b.insert(5, ["X", 5, 9])
    for r in range(6, 13):
        b[r][2] = F("B%d*2" % (r + 1), b[r][2].value)
    v = _open2(win, tmp_path, a, b)
    gone = next(r for r, m in enumerate(v._diff_row_meta) if m[0] is None)
    _on(v)
    _stage(v, [(3, 2), (gone, 0)])
    staged = dict(v._staged)
    box.answer = QMessageBox.No
    v._save_staged("b")
    assert _wait(lambda: box) and _wait(lambda: not v._saving_now())
    assert v._staged == staged and v.formula_btn.isChecked() and v.formula_btn.isEnabled()
    box.answer = QMessageBox.Yes
    _save(v, box)
    assert _cell(_paths(tmp_path)[1], "C4")[0] == "B4*2"


# ── 병합할 수 없는 까닭 ──────────────────────────────────────────────────────

def test_a_cell_merged_as_a_value_asks_for_a_refresh(win, box, tmp_path):  # noqa: F811
    b = _rooms()
    b[3][2] = 7
    v = _open2(win, tmp_path, _rooms(), b)
    _stage(v, [(3, 2)])
    _save(v, box)
    assert _wait(lambda: v._notes is not None) and _cell(_paths(tmp_path)[1], "C4") == (None, "206")
    _on(v)
    assert _parts(v)[1] == "이미 병합한 셀 1개의 수식은 새로고침(F5)한 후 병합할 수 있습니다."
    table = v.panel_a.table
    _pick(table, [(3, 2)])
    table.setFocus()
    QTest.keyClick(table, Qt.Key_Right, Qt.AltModifier)
    assert not v._staged and v.status.currentMessage() == "이미 병합한 셀입니다. 수식을 병합하려면 새로고침(F5)하세요."
    v._run_refresh()
    assert _wait(_ready(v)) and v._formula_only == {(3, 2)}


def test_while_the_formulas_are_being_checked(win, box, tmp_path, monkeypatch):  # noqa: F811
    go, real = threading.Event(), vn.check
    monkeypatch.setattr(vn, "check", lambda *a: (go.wait(20), real(*a))[1])
    try:
        v = win.open_file_compare(_book(_paths(tmp_path)[0], {"Plan": _rooms()}),
                                  _book(_paths(tmp_path)[1], {"Plan": _mixed((3,), Z6=5)}))
        assert _wait(lambda: v.status.currentMessage().startswith("비교 완료"))
        _on(v)
        assert _parts(v)[1] == "수식 차이를 확인하는 중입니다."
        _stage(v, [(3, 2)])
        assert box.pop() == ("알림", "수식 차이를 확인하고 있습니다. 완료된 후 다시 시도하세요.")
        _stage(v, [(6, 1)])                        # 값이 다른 셀은 기다리지 않는다
        assert v._staged == {(6, 1): DIR_A2B} and _shown(v) == [6]
    finally:
        go.set()
    assert _wait(lambda: v._notes is not None) and _shown(v) == [3, 6] and _kind(v, 3, 2) == "changed"


def test_arrays_stay_out_and_say_why(win, box, tmp_path):  # noqa: F811
    a, b = _rooms(), _rooms()
    a[3][2] = F("SUM(B2:B4*2)", 206, ' t="array" ref="C4"')
    v = _open2(win, tmp_path, a, b)
    _on(v)
    assert v._formula_only == {(3, 2)}, "B 의 수식은 A 로 가져올 수 있다"
    _stage(v, [(3, 2)])
    assert not v._staged and box.pop()[1] == "A 파일의 셀에 병합할 수 있는 수식이 없습니다."
    b[3][2] = 206
    (tmp_path / "2").mkdir()
    w = _open2(win, tmp_path / "2", a, b)
    _on(w)
    assert not w._formula_only
    _stage(w, [(3, 2)])
    assert not w._staged and box.pop()[1] == "값이 같은 셀의 배열 수식과 데이터 표는 병합할 수 없습니다."


def test_equal_array_formulas_are_kept(win, box, tmp_path):  # noqa: F811
    """두 파일의 배열 수식이 같으면 값이 달라도 수식이 남는다 — 값으로 바뀐다고 말하지 않는다."""
    a, b = _rooms(), _rooms()
    for rows, x in ((a, 7), (b, 5)):
        rows[3][2] = F("B4:B5*2", x, ' t="array" ref="C4:C5"')
        rows[4][2] = x + 1
    v = _open2(win, tmp_path, a, b)
    _stage(v, [(3, 2)])
    assert "배열 수식의 나머지 셀 1개" in _staged_parts(v)[1], "꺼짐이면 값으로 바뀐다"
    v._undo()
    _on(v)
    _stage(v, [(3, 2)])
    assert _staged_parts(v) == ["병합 준비: 셀 1개", "수식 포함: 수식 1개", "[저장]을 클릭하면 파일에 반영됩니다."]
    text = _save(v, box)
    assert "배열" not in text and _cell(_paths(tmp_path)[1], "C4")[0] == "B4:B5*2"


def test_unlike_array_formulas_say_the_rest_turns_into_values(win, box, tmp_path):  # noqa: F811
    """배열 수식은 옮기지 못해 첫 셀이 값이 된다 — 준비하지 않은 나머지 셀의 수식도 사라지므로 알린다."""
    a, b = _rooms(), _rooms()
    for rows, f, x in ((a, "B4:B5*2", 7), (b, "B4:B5*3", 5)):
        rows[3][2] = F(f, x, ' t="array" ref="C4:C5"')
        rows[4][2] = x + 1
    v = _open2(win, tmp_path, a, b)
    _on(v)
    _stage(v, [(3, 2)])
    assert "값으로 대체: 배열 수식의 나머지 셀 1개" in _save(v, box)


def test_a_formula_that_is_already_there_is_explained(win, box, tmp_path):  # noqa: F811
    """새 행이 합계 아래에 붙으면 받는 파일의 합계는 나뉜 범위가 된다 — 다시 병합해도 바뀔 것이 없다."""
    def book(n):
        return [["K", "N"]] + [["k%d" % i, i] for i in range(1, n)] + [["Sum", F("SUM(B2:B%d)" % n, n * (n - 1) // 2)]]
    v = _open2(win, tmp_path, book(5), book(4))
    _on(v)
    _stage(v, [(r, c) for r in range(1, 6) for c in range(2)])
    _save(v, box)
    assert _cell(_paths(tmp_path)[1], "B5")[0] == "SUM(B2:B4,B6)"
    v._run_refresh()
    assert _wait(_ready(v)) and v._formula_only == {(5, 1)}
    _stage(v, [(5, 1)])
    assert _save(v, box).splitlines()[:2] == ["저장된 셀이 없습니다.", "저장할 파일의 수식과 같아 저장하지 않음: 셀 1개"]


def test_the_rest_is_saved_before_the_formulas_are_located(win, box, tmp_path):  # noqa: F811
    """저장하고 다시 비교한 뒤에는 셀을 고를 때까지 수식 위치를 모른다 — 수식째 저장한 셀을 빈 셀로 세지 않는다."""
    a, b = _rooms(), _rooms()
    a[3][1], b[4][2] = 999, F('IF(B5>0,"","x")', "")
    v = _open2(win, tmp_path, a, b)
    _on(v)
    _stage(v, [(3, 1)])
    _stage(v, [(4, 2)], DIR_B2A)
    _save(v, box)
    assert v._staged == {(4, 2): DIR_B2A} and v._formula_flags["b"] is None
    text = _save(v, box, "a")
    assert "수식으로 저장: 셀 1개" in text and "빈 셀" not in text


def test_formula_colour_follows_shifted_columns(win, tmp_path):  # noqa: F811
    """열이 밀린 비교에서 수식의 글자색이 그 수식의 열에 붙는다(예전에는 파일의 열 번호를 화면 열로 읽었다)."""
    a = [["K", "N", "V", "F"], ["a", "n", 1, F("C2*2", 2)], ["b", "n", 2, F("C3*2", 4)]]
    b = [["K", "V", "F"], ["a", 1, F("B2*2", 2)], ["b", 3, F("B3*2", 6)]]
    v = _open2(win, tmp_path, a, b)
    _pick(v.panel_a.table, [(1, 0)])
    assert _wait(lambda: v._formula_flags["b"] is not None and v._formula_flags["a"] is not None)
    for panel in (v.panel_a, v.panel_b):
        m = panel.table.model()
        assert [(r, c) for r in range(3) for c in range(4) if m.is_formula(r, c)] == [(1, 3), (2, 3)]
