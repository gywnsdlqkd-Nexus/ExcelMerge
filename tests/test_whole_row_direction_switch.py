# -*- coding: utf-8 -*-
"""2파일 — 한쪽에만 있는 행의 병합 방향을 바꾸면 같은 행의 반대 방향 준비가 남지 않는다(검수 보완 2회차 F4).

A 에만 있는 행 ID5 와 A 에만 있는 열 AOnly 가 있을 때, ID5 를 'B → A'(A 에서 행 삭제)로 준비했다가 같은 칸을
'A → B'(B 로 행 복사)로 바꾸면 AOnly 칸만 B→A 로 남았다. 화면은 행 전체가 주황이라 구분되지 않았고, A 를
먼저 저장하면 그 한 칸이 행 삭제로 넓혀져 ID5 가 A 에서도 B 에서도 사라졌다.
모두 합성 데이터, offscreen.
"""
import time

import openpyxl
import pytest
from PyQt5.QtWidgets import QApplication

from excelmerge.constants import DIR_A2B, DIR_B2A
from excelmerge.loaders import clear_values_cache, load_values_any
from excelmerge.merge_build import opposite_on_one_side_rows

A = [["ID", "Name", "Val", "AOnly"], ["1", "a", "10", "p"], ["2", "b", "20", "q"],
     ["5", "e", "50", "r"]]
B = [["ID", "Name", "Val"], ["1", "a", "10"], ["2", "b", "20"]]


def _xlsx(path, rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "S"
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


def _vals(path):
    clear_values_cache()
    return load_values_any(path, None, "S")


@pytest.fixture
def view(qapp, monkeypatch, tmp_path, discard_answer):
    from excelmerge import diff_view as dv
    from excelmerge.main_window import MainWindow
    for name in ("information", "warning", "critical"):
        monkeypatch.setattr(dv.QMessageBox, name, staticmethod(lambda *a, **k: None))
    a = _xlsx(tmp_path / "a.xlsx", A)
    b = _xlsx(tmp_path / "b.xlsx", B)
    w = MainWindow()
    w.show()
    v = w.open_file_compare(a, b)
    assert _wait(lambda: bool(v._diff_matrix)
                 and v.status.currentMessage().startswith("비교 완료"))
    yield v
    w.close()
    w.deleteLater()
    qapp.processEvents()


def _row5(v):
    return next(r for r, (ar, br) in enumerate(v._diff_row_meta) if br is None and ar is not None)


def _pick(v, cells):
    v.panel_a.table.get_selected_cells = lambda: set(cells)
    v.panel_b.table.get_selected_cells = lambda: set()


def test_pure_rule_only_touches_one_side_rows():
    meta = [(0, 0), (1, 1), (2, None)]
    staged = {(1, 1): DIR_B2A, (2, 3): DIR_B2A, (2, 1): DIR_A2B}
    assert opposite_on_one_side_rows(DIR_A2B, meta, {(2, 1)}, staged) == {(2, 3)}
    # 양쪽에 있는 행은 칸마다 방향이 달라도 된다
    assert opposite_on_one_side_rows(DIR_A2B, meta, {(1, 2)}, staged) == set()


def test_switching_direction_releases_the_other_direction(view):
    v = view
    r = _row5(v)
    _pick(v, {(r, 1)})
    v._stage_selected(DIR_B2A)
    assert set(v._staged.values()) == {DIR_B2A} and len(v._staged) == 4
    _pick(v, {(r, 1)})
    v._stage_selected(DIR_A2B)
    assert set(v._staged.values()) == {DIR_A2B}, f"반대 방향 준비가 남았다: {v._staged}"
    assert len(v._staged) == 3                   # 대상(B)에 없는 AOnly 는 쓸 자리가 없다
    assert not v.panel_a.save_btn.isEnabled() and v.panel_b.save_btn.isEnabled()
    v._save_staged("b")
    assert _wait(lambda: not v._saving_now() and v.status.currentMessage().startswith("비교 완료"))
    assert _vals(v.panel_a.get_path()) == A, "A 의 행이 지워졌다"
    assert _vals(v.panel_b.get_path())[-1] == ["5", "e", "50"]


def test_undo_after_switching_restores_the_previous_direction(view):
    v = view
    r = _row5(v)
    _pick(v, {(r, 1)})
    v._stage_selected(DIR_B2A)
    before = dict(v._staged)
    _pick(v, {(r, 1)})
    v._stage_selected(DIR_A2B)
    v._undo()
    assert v._staged == before, "Ctrl+Z 가 바꾸기 전 준비(행 삭제 4칸)로 되돌리지 않았다"
    v._undo()
    assert not v._staged


def test_restaging_the_same_row_in_the_same_direction_undoes_one_step_at_a_time(view):
    """같은 전용 행의 다른 칸을 같은 방향으로 다시 준비하면(행째 확장으로 칸 묶음이 같다) Ctrl+Z 한 번은
    그 동작만 되돌린다 — 앞 동작의 준비까지 풀지 않는다. 바뀐 칸이 없던 동작을 되돌릴 때는 칸 수를 부풀려
    말하지 않는다(검수 보완 3회차 F4)."""
    v = view
    r = _row5(v)
    _pick(v, {(r, 1)})
    v._stage_selected(DIR_A2B)
    first = dict(v._staged)
    assert len(first) == 3
    _pick(v, {(r, 2)})
    v._stage_selected(DIR_A2B)
    assert v._staged == first
    v._undo()
    assert v._staged == first, "Ctrl+Z 한 번에 앞 동작의 준비까지 풀렸다"
    msg = v.status.currentMessage()
    assert "3개 취소" not in msg and "바뀐 칸이 없던" in msg, msg
    v._undo()
    assert not v._staged
    assert "병합 준비 3개 취소" in v.status.currentMessage()
    v._undo()
    assert "되돌릴 병합 준비 동작이 없습니다" in v.status.currentMessage()

