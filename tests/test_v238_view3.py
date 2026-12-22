# -*- coding: utf-8 -*-
"""v238 3파일 병합 — 병합 준비를 '최종 칸 집합을 정한 뒤 규칙 검사' 로 바꾼 것과 저장 안내.

여기 있는 재현은 v237 검수(three_way-01 · 02 · 05, multi-1 ~ 4)에서 틀린 값이 저장되거나 묻지 않고
넘어간 경우다. 합성 데이터만 쓴다.
"""
import os
import stat
import time

import openpyxl
import pytest
from PyQt5.QtWidgets import QApplication

from excelmerge.diff3_engine import SRC_LEFT, SRC_RIGHT
from excelmerge.loaders import clear_values_cache, load_values_any

H = ["ID", "V", "W"]
BASE = [H, [1, "a", "p"], [2, "b", "q"], [3, "c", "r"]]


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


def _vals(path, sheet="Data"):
    clear_values_cache()
    return load_values_any(path, None, sheet)


@pytest.fixture
def win(qapp, monkeypatch):
    from excelmerge import diff3_view as dv
    from excelmerge.main_window import MainWindow
    w = MainWindow()
    w.dialogs, w.answer = [], dv.QMessageBox.Yes          # [(제목, 본문)]
    for name in ("information", "warning", "critical", "question"):
        def rec(_p, title, text, *a, _n=name, **k):
            w.dialogs.append((title, text))
            return w.answer if _n == "question" else None
        monkeypatch.setattr(dv.QMessageBox, name, staticmethod(rec))
    w.show()
    yield w
    w.close()
    w.deleteLater()
    qapp.processEvents()


def _done(view):
    return (not view._computing and view._load_ctx is not None
            and "비교 완료" in view.status.currentMessage())


def _open(win, tmp_path, left, base, right, result=False):
    sheets = lambda x: x if isinstance(x, dict) else {"Data": x}
    paths = [_xlsx(tmp_path / f"{n}.xlsx", sheets(x))
             for n, x in (("left", left), ("base", base), ("right", right))]
    res = str(tmp_path / "result.xlsx") if result else ""
    view = win.open_merge3(*paths, res)
    assert _wait(lambda: _done(view)), view.status.currentMessage()
    if result and len(view._sheet_names) > 1:
        assert _wait(lambda: view._changed_sheets is not None)
    return view, *paths, res


def _row(view, key):
    return next(i for i, row in enumerate(view._matrix) if key in row[0][1:])


def _cells(view, key):
    r = _row(view, key)
    return [(r, c) for c in range(len(view._matrix[r]))]


def _all(view):
    return [(r, c) for r in range(1, len(view._matrix)) for c in range(len(view._matrix[r]))]


def _select(view, cells):
    from PyQt5.QtCore import QItemSelection, QItemSelectionModel
    t = view.panel_b.table
    sel = QItemSelection()
    for r, c in cells:
        idx = t.model().index(r, c)
        sel.select(idx, idx)
    t.selectionModel().select(sel, QItemSelectionModel.ClearAndSelect)


def _stage(view, cells, direction):
    _select(view, cells)
    view._stage_selected(direction)
    return view.status.currentMessage()


def _unstage(view, cells):
    _select(view, cells)
    view._unstage_selected()


def _save(view, role=None):
    view._save(role)
    assert _wait(lambda: not view._saving_now())
    return view.status.currentMessage()


def _decisions(view):
    return {role: (dict(st), dict(mg)) for role, (st, mg) in view._targets.items()}


# ── 1) 고른 쪽 값이 대상과 같으면 반대쪽 결정을 푼다 ─────────────────────────

THEIRS = [H, [1, "T1", "p"], [3, "c", "r"], [5, "T5", "t"]]        # 1 수정 · 2 삭제 · 5 추가


@pytest.mark.parametrize("key,left_out", [("1", 1), ("2", 3), ("5", 3)])
def test_p4v_yours_over_an_auto_merged_theirs_change(win, tmp_path, key, left_out):
    """yours 를 골랐는데 '가져올 것이 없습니다' 로 끝나고 theirs 의 수정 · 행 삭제 · 새 행이 저장됐다."""
    view, *_x, res = _open(win, tmp_path, THEIRS, BASE, BASE, result=True)
    before = _decisions(view)
    msg = _stage(view, _cells(view, key), "r>b")
    assert f"왼쪽 결정 {left_out}칸을 풀어 가운데 값을 유지" in msg, msg
    assert not win.dialogs
    after = _decisions(view)
    view._undo_last()
    assert _decisions(view) == before
    _stage(view, _cells(view, key), "r>b")
    assert _decisions(view) == after
    assert _save(view).startswith("저장 완료")
    want = [H, ["1", "T1", "p"], ["3", "c", "r"], ["5", "T5", "t"]]
    want = {"1": [H, ["1", "a", "p"], *want[2:]],
            "2": [want[0], want[1], ["2", "b", "q"], *want[2:]],
            "5": want[:3]}[key]
    assert _vals(res) == want


def test_p4v_select_everything_as_yours(win, tmp_path):
    right = [*BASE[:3], [3, "c", "Y3"]]
    view, *_x, res = _open(win, tmp_path, THEIRS, BASE, right, result=True)
    _stage(view, _all(view), "r>b")
    _save(view)
    assert _vals(res) == [[str(v) for v in r] for r in right]


@pytest.mark.parametrize("target", ["l", "r"])
@pytest.mark.parametrize("key", ["1", "2", "5"])
def test_side_target_releases_the_opposite_decision(win, tmp_path, target, key):
    """양옆 파일이 대상일 때도 — 대상과 남은 쪽이 같고 가운데만 다르다."""
    view, l, b, r, _ = _open(win, tmp_path, BASE, THEIRS, BASE)
    other = "r" if target == "l" else "l"
    _stage(view, _cells(view, key), f"b>{target}")
    assert view._targets[target][0]
    msg = _stage(view, _cells(view, key), f"{other}>{target}")
    assert "가운데 쪽 결정" in msg and "값을 유지" in msg
    assert view._targets[target] == ({}, {}) and not view._dirty_t[target]
    view._undo_last()
    assert view._targets[target][0]


def test_releasing_a_saved_merge_is_counted_and_leaves_the_file(win, tmp_path):
    view, *_x, res = _open(win, tmp_path, THEIRS, BASE, BASE, result=True)
    _save(view)
    assert _vals(res)[1] == ["1", "T1", "p"]
    _stage(view, _cells(view, "1"), "r>b")
    assert view.pending_cells() == 0 and view.unmerged_unsaved() == 1
    view._undo_last()
    assert view.unmerged_unsaved() == 0
    _stage(view, _cells(view, "1"), "r>b")
    _save(view)
    assert view.unmerged_unsaved() == 0 and _vals(res)[1] == ["1", "a", "p"]


# ── 2) 새 행은 고른 쪽 값으로 행 전체 ───────────────────────────────────────

@pytest.mark.parametrize("whole", [False, True])
def test_new_row_keeps_blanks_of_the_picked_side(win, tmp_path, whole):
    """가운데 행의 빈칸에 오른쪽 값 X 가 섞여 저장됐다."""
    one = [H, [1, "a", "p"]]
    view, l, *_ = _open(win, tmp_path, one, [*one, [5, "new", None]], [*one, [5, "new", "X"]])
    cells = _cells(view, "5")
    msg = _stage(view, cells if whole else cells[:1], "b>l")
    assert "병합 준비 3칸" in msg and view.pending_cells() == 3
    assert set(view._targets["l"][0].values()) == {SRC_LEFT}         # 왼쪽을 가운데에 둔 모양의 왼쪽 = 가운데
    _save(view, "l")
    assert _vals(l)[-1] == ["5", "new", ""]


@pytest.mark.parametrize("whole", [False, True])
def test_p4v_new_row_from_one_side(win, tmp_path, whole):
    """행 전체를 고르면 고른 쪽 그대로. 한 칸이면 다른 충돌 칸은 사람 몫, 나머지는 고른 쪽 값(빈칸 포함)."""
    head = ["ID", "V", "W", "X"]
    base = [head, [1, "a", "p", "x"]]
    view, *_x, res = _open(win, tmp_path, [*base, [50, "L", None, "LX"]], base,
                           [*base, [50, "R", "RV", "RX"]], result=True)
    assert not view._staged                            # 충돌 있는 새 행은 자동 병합에서 빠진다
    r = _row(view, "50")
    msg = _stage(view, _cells(view, "50") if whole else [(r, 1)], "l>b")
    want = {(r, c): SRC_LEFT for c in ((0, 1, 2, 3) if whole else (0, 1, 2))}
    assert view._staged == want
    assert ("새 행의 충돌 1칸은 남김" in msg) is not whole
    if not whole:                                      # 남긴 충돌만 오른쪽으로 — 먼저 정한 칸은 그대로
        _stage(view, [(r, 3)], "r>b")
        assert view._staged == {**want, (r, 3): SRC_RIGHT}
    _save(view)
    assert _vals(res)[-1] == ["50", "L", "", "LX" if whole else "RX"]


def test_blank_choice_survives_a_key_change(win, tmp_path):
    """키를 바꿔 결정을 되살릴 때도 고른 쪽 빈칸이 다른 파일 값으로 채워지지 않는다 — 한쪽에 없는 열은
    위치 기준으로 넘어가면 다시 찾지 못해 행을 새로 채운다."""
    base = [["ID", "K", "V"], [1, "k1", "a"]]
    left = [["ID", "K", "V", "N"], [1, "k1", "a", "n"], [5, "k5", "L", "LN"]]
    right = [["ID", "K", "V"], [1, "k1", "a"], [5, "k5", None]]
    view, l, b, *_ = _open(win, tmp_path, left, base, right)
    _stage(view, _cells(view, "5"), "r>b")
    for col in (-1, 0, 1):
        view._on_key_col_changed(col)
        assert _wait(lambda: _done(view) and view._carry is None)
    dec = view._staged
    assert dec and set(dec.values()) == {SRC_RIGHT}
    _save(view)
    assert _vals(b)[-1] == ["5", "k5", ""]


# ── 3) 행째 확장으로 덧붙는 칸도 '받는 쪽 · 주는 쪽 하나만' ──────────────────

ONE = [H, [1, "a", "p"]]


def test_new_row_with_a_busy_cell_is_refused_whole(win, tmp_path):
    """가운데가 5행 V 를 오른쪽에서 받기로 했는데 그 행을 왼쪽으로 보내면 고치기 전 값이 갔다."""
    view, l, b, *_ = _open(win, tmp_path, ONE, [*ONE, [5, "B5", "q"], [6, "B6", "q"]],
                           [*ONE, [5, "R5", "q"], [6, "B6", "q"]])
    r = _row(view, "5")
    _stage(view, [(r, 1)], "r>b")
    _stage(view, _cells(view, "5"), "b>l")
    assert view._targets["l"] == ({}, {})
    assert "행 전체를 준비하지 않습니다" in win.dialogs[-1][1]
    # 물리지 않은 행과 함께 고르면 그 행만 — 몇 행이 왜 빠졌는지와 실제 칸 수를 알린다
    msg = _stage(view, _cells(view, "5") + _cells(view, "6"), "b>l")
    assert "병합 준비 3칸" in msg and "행 1개(5)은 다른 병합 준비에 물린 칸이 있어" in msg, msg
    assert {k[0] for k in view._targets["l"][0]} == {_row(view, "6")}


def test_row_removal_over_a_source_cell_is_refused(win, tmp_path):
    """오른쪽 → 가운데로 주기로 한 칸이 있는 행의 옆 칸으로 삭제를 걸면 출처 행이 통째로 지워졌다."""
    view, *_ = _open(win, tmp_path, ONE, [*ONE, [5, "B5", "q"]], [*ONE, [5, "R5", "q"]])
    r = _row(view, "5")
    _stage(view, [(r, 1)], "r>b")
    _stage(view, [(r, 2)], "l>r")
    assert view._targets["r"] == ({}, {}) and win.dialogs


# ── 4) 저장 대기 · 푼 병합은 '지금 결정 ≠ 저장한 결정' ───────────────────────

@pytest.mark.parametrize("again", ["l>b", "r>b"])
def test_restaged_then_cancelled_saved_cell_is_asked(win, tmp_path, discard_answer, again):
    view, l, b, r, _ = _open(win, tmp_path, [H, [1, "L", "p"]], [H, [1, "a", "p"]],
                             [H, [1, "R", "p"]])
    _stage(view, [(1, 1)], "l>b")
    _save(view)
    msg = _stage(view, [(1, 1)], again)
    if again == "l>b":                                # 이미 저장한 것과 같다 — 준비로 세지 않는다
        assert view.pending_cells() == 0 and "이미" in msg and not view._dirty_t["b"]
    _unstage(view, [(1, 1)])
    assert view.pending_cells() == 0 and view.unmerged_unsaved() == 1
    discard_answer.answer = False
    view._run_refresh()
    assert "병합을 푼 1칸" in discard_answer.calls[-1][1]


def test_undone_target_does_not_block_ctrl_s(win, tmp_path):
    view, l, b, r, _ = _open(win, tmp_path, [H, [1, "L", "p"]], [H, [1, "a", "p"]],
                             [H, [1, "R", "p"]])
    _stage(view, [(1, 1)], "b>l")
    view._undo_last()
    assert not view.panel_l.save_btn.isEnabled()
    _stage(view, [(1, 1)], "r>b")
    assert _save(view).startswith("저장 완료")
    assert _vals(b)[1] == ["1", "R", "p"] and _vals(l)[1] == ["1", "L", "p"]


def test_three_way_05_kept_row_leaves_no_false_conflict(win, tmp_path):
    """삭제 vs 수정 — 남긴 쪽에서 고친 칸 하나를 고르면 값이 같은 나머지 칸은 충돌로 남지 않는다. 고르지 않은
    진짜 수정 칸은 그대로 남아 저장 때 묻는다."""
    left = [H, [1, "a", "p"], [2, "L2", "q"], [3, "L3", "LW"]]
    view, *_x, res = _open(win, tmp_path, left, BASE, [H, [1, "a", "p"]], result=True)
    msg = _stage(view, [(_row(view, "2"), 1)], "l>b")
    assert "값이 같은 충돌 2칸도 함께 정리" in msg
    _stage(view, [(_row(view, "3"), 1)], "l>b")
    assert view._count_open()[0] == 1                  # 3행 W 만
    _save(view)
    assert any("고르지 않은 충돌 1칸" in t for _h, t in win.dialogs)
    assert _vals(res) == [H, ["1", "a", "p"], ["2", "L2", "q"], ["3", "L3", "r"]]


# ── 5) P4V — 바꿀 칸이 0 이어도 결과를 쓴다 ─────────────────────────────────

def test_p4v_result_can_be_saved_with_nothing_to_merge(win, tmp_path):
    view, l, b, r, res = _open(win, tmp_path, BASE, BASE, BASE, result=True)
    assert view.save_btn.isEnabled() and view.result_unsaved()
    assert _save(view).startswith("저장 완료")
    assert _vals(res) == _vals(b) and not view.result_unsaved()
    assert "바뀐 칸 없음" in win.dialogs[-1][1]
    assert not view.save_btn.isEnabled()
    before = os.stat(res).st_mtime_ns
    assert _save(view) == "저장할 변경이 없습니다." and os.stat(res).st_mtime_ns == before


def test_p4v_empty_save_keeps_the_guards(win, tmp_path):
    from excelmerge import diff3_view as dv
    col = [[*r, "n"] for r in BASE]
    col[0][-1] = "NEW"
    view, *_x, res = _open(win, tmp_path, {"Data": col, "Other": col}, {"Data": BASE, "Other": BASE},
                           {"Data": BASE, "Other": BASE}, result=True)
    _save(view)
    assert win.dialogs[-1][0] == "열어 보지 않은 시트" and not os.path.exists(res)
    view.sheet_tabs.setCurrentIndex(1)
    assert _wait(lambda: view._current_sheet == "Other" and _done(view))
    win.answer = dv.QMessageBox.No
    _save(view)
    assert "[Data] 들어가지 않는 열: NEW(왼쪽, 4칸)" in win.dialogs[-1][1]
    assert not os.path.exists(res) and view.result_unsaved()
    _xlsx(res, {"Data": ONE})                          # 결과 파일이 밖에서 생겼다
    win.answer = dv.QMessageBox.Yes
    _save(view)
    assert "밖에서 바뀌었습니다" in win.dialogs[-1][1] and _vals(res)[1] == ["1", "a", "p"]


def test_save_is_not_offered_until_the_comparison_finishes(win, tmp_path):
    view, *_x, res = _open(win, tmp_path, BASE, BASE, BASE, result=True)
    view._on_error("읽기 실패")                        # 비교가 끝난 화면의 오류는 저장을 막지 않는다
    assert view.save_btn.isEnabled()
    view._run_compare()
    assert not view.save_btn.isEnabled()
    view._forget_inflight()
    view._on_error("읽기 실패")                        # 비교하지 못한 채로는 원본을 결과로 쓰지 않는다
    assert not view.save_btn.isEnabled()
    view._save()
    assert not view._saving_now() and not os.path.exists(res)


# ── 6) 안내 ──────────────────────────────────────────────────────────────────

def _with_formula(path, ref, formula):
    wb = openpyxl.load_workbook(path)
    wb["Data"][ref] = formula
    wb.save(path)


def test_effects_in_status_and_save_dialog_cover_all_sheets(win, tmp_path):
    """준비 상태바와 저장 완료 창이 '수식이 값으로 · 값이 빈칸으로 · 끝에 붙는 새 행' 을 센다."""
    base = [H, [1, "a", 10], [2, "b", 20], [9, "z", 90]]
    left = [H, [1, None, 11], [2, "b", 20], [4, "n", 40], [9, "z", 90]]
    paths = [_xlsx(tmp_path / f"{n}.xlsx", {"Data": x, "Other": x})
             for n, x in (("left", left), ("base", base), ("right", base))]
    _with_formula(paths[1], "C2", "=5+5")              # 값 캐시가 없어 가운데 값은 빈칸으로 읽힌다
    view = win.open_merge3(*paths)
    assert _wait(lambda: _done(view))
    _select(view, [(1, 1)])
    assert _wait(lambda: view._formulas.get("Data"))
    msg = _stage(view, _all(view), "l>b")
    assert ("수식 1칸이 값으로 바뀜 · 값이 있던 1칸이 빈칸이나 오류 값(#N/A 등)이 됨 · "
            "새 행 1개는 화면 자리가 아니라 시트 끝에 붙음") in msg, msg
    view.sheet_tabs.setCurrentIndex(1)
    assert _wait(lambda: view._current_sheet == "Other" and _done(view))
    _stage(view, [(1, 1)], "l>b")
    msg = _save(view)
    assert "고친 칸 3개 · 새 행 1개" in msg, msg
    text = win.dialogs[-1][1]
    assert "수식 1칸이 값으로 바뀜 · 값이 있던 2칸이 빈칸이나 오류 값(#N/A 등)이 됨 · 새 행 1개는" in text, text
    # 실제 파일과 맞는 숫자인가
    assert _vals(paths[1]) == [H, ["1", "", "11"], ["2", "b", "20"], ["9", "z", "90"], ["4", "n", "40"]]
    assert _vals(paths[1], "Other")[1] == ["1", "", "10"]


def test_left_out_columns_are_named_with_a_limit(win, tmp_path):
    names = [f"N{i}" for i in range(7)]
    left = [H + names, *([*r, *["x"] * 7] for r in BASE[1:])]
    right = [H + ["R0"], *([*r, "y"] for r in BASE[1:])]
    view, *_ = _open(win, tmp_path, left, BASE, right, result=True)
    line = next(x for x in view._left_out_report() if "들어가지 않는 열" in x)
    assert "N0(왼쪽, 4칸)" in line and "외 3개" in line and "N5" not in line, line
    sub = tmp_path / "right_only"
    sub.mkdir()
    view, *_ = _open(win, sub, BASE, BASE, right, result=True)
    assert any("들어가지 않는 열: R0(오른쪽, 4칸)" in x for x in view._left_out_report())


def test_read_only_mark_tooltip_and_reason(win, tmp_path):
    from excelmerge.merge_notes import READ_ONLY_HINT
    view, l, b, r, _ = _open(win, tmp_path, [H, [1, "L", "p"]], [H, [1, "a", "p"]],
                             [H, [1, "R", "p"]])
    os.chmod(b, stat.S_IREAD)
    try:
        view.refresh_read_only()
        assert not view.panel_b.read_only_label.isHidden() and view.panel_l.read_only_label.isHidden()
        assert READ_ONLY_HINT in view.save_btn.toolTip()
        assert READ_ONLY_HINT not in view.panel_l.save_btn.toolTip()
        _stage(view, [(1, 1)], "l>b")
        _save(view)
        assert win.dialogs[-1][0] == "저장할 수 없음" and READ_ONLY_HINT in win.dialogs[-1][1]
    finally:
        os.chmod(b, stat.S_IWRITE | stat.S_IREAD)
    _save(view)                                        # 체크아웃하고 돌아와 저장 — 표시도 걷힌다
    assert view.panel_b.read_only_label.isHidden() and READ_ONLY_HINT not in view.save_btn.toolTip()


def test_p4v_read_only_mark_is_about_the_result_file(win, tmp_path):
    """P4V 의 세 입력은 임시 파일이라 읽기 전용이어도 쓰지 않는다 — 결과 파일만 본다."""
    view, l, b, r, res = _open(win, tmp_path, BASE, BASE, BASE, result=True)
    _xlsx(res, {"Data": BASE})
    for ro in (b, res):
        os.chmod(ro, stat.S_IREAD)
        try:
            view.refresh_read_only()
            assert view.panel_b.read_only_label.isHidden() is (ro == b)
        finally:
            os.chmod(ro, stat.S_IWRITE | stat.S_IREAD)


# ── 7) 겹치는 ID ─────────────────────────────────────────────────────────────

KEYS = ["UniqueID", "TextID", "ko"]
K_BASE = [KEYS, [1, "T_A", "가"], [2, "T_B", "나"]]
K_LEFT = [KEYS, [1, "T_A", "가"], [9, "T_B", "나2"]]            # 2 를 지우고 9 를 넣음


def _dup_asks(win):
    return [t for h, t in win.dialogs if h.startswith("겹치는 ID")]


def test_new_duplicate_id_is_asked_once_and_no_keeps_the_staging(win, tmp_path):
    from excelmerge import diff3_view as dv
    view, l, b, r, _ = _open(win, tmp_path, K_LEFT, K_BASE, K_BASE)
    _stage(view, _cells(view, "9"), "l>b")
    win.answer = dv.QMessageBox.No
    msg = _save(view)
    assert msg.startswith("저장하지 않음 — 겹치는 ID TextID 1개"), msg
    assert "T_B" in _dup_asks(win)[0] and view.pending_cells() == 3 and len(_vals(b)) == 3
    win.answer = dv.QMessageBox.Yes
    assert _save(view).startswith("저장 완료") and len(_dup_asks(win)) == 2
    # 같은 겹침만 있는 다음 저장은 묻지 않고, 겹침이 풀렸다가 다시 생기면 묻는다
    _stage(view, _cells(view, "2"), "l>b")
    _save(view)
    assert len(_dup_asks(win)) == 2
    _unstage(view, _cells(view, "2"))
    _save(view)
    assert len(_dup_asks(win)) == 3


def test_duplicates_are_checked_on_stashed_sheets_and_side_targets(win, tmp_path):
    view, l, b, r, _ = _open(win, tmp_path, {"S1": K_LEFT, "S2": BASE}, {"S1": K_BASE, "S2": BASE},
                             {"S1": K_BASE, "S2": BASE})
    _stage(view, _cells(view, "9"), "l>r")
    view.sheet_tabs.setCurrentIndex(1)
    assert _wait(lambda: view._current_sheet == "S2" and _done(view))
    _save(view, "r")
    assert len(_dup_asks(win)) == 1 and "[S1] TextID 1개" in _dup_asks(win)[0]


def test_ref_break_retry_does_not_ask_duplicates_again(win, tmp_path):
    base = [KEYS, [1, "T_A", "가"], [2, "T_B", "나"], [3, "T_C", "다"]]
    left = [KEYS, [3, "T_C", "다"], [9, "T_B", "나2"]]            # 1 · 2 를 지우고 9 를 넣음
    paths = [_xlsx(tmp_path / f"{n}.xlsx", {"Data": x})
             for n, x in (("left", left), ("base", base), ("right", base))]
    _with_formula(paths[1], "D4", "=B2")               # 1(파일 2행)을 지우면 #REF!
    view = win.open_merge3(*paths)
    assert _wait(lambda: _done(view))
    _stage(view, _cells(view, "1") + _cells(view, "9"), "l>b")
    view._save()
    assert _wait(lambda: view.status.currentMessage().startswith("저장 완료"))
    asked = [h for h, _t in win.dialogs]
    assert asked.count("겹치는 ID 가 생깁니다") == 1 and asked.count("수식이 깨집니다") == 1, asked
    assert [r[0] for r in _vals(paths[1])] == ["UniqueID", "2", "3", "9"]
