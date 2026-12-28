# -*- coding: utf-8 -*-
"""여러 열을 묶은 키로 처음부터 끝까지(v241) — 머리글 선택 → 키 설정 → 병합 준비 → 저장 → 파일을 다시 읽음 → 새 창에서
키가 되살아남. CSV · JSON 은 비교 전용이라 xlsx 로 병합하는 쪽(A)으로 둔다. 합성 데이터만 쓴다."""
import csv
import json

import openpyxl
import pytest
from PyQt5.QtCore import QItemSelection, QItemSelectionModel

from excelmerge.constants import DIR_A2B, STATUS_SAME
from excelmerge.main_window import MainWindow
from test_v240_nav import _book, _wait, win  # noqa: F401  win 은 fixture
from test_v241_keys_view import _changed, _entries, _parts, _settle, menu  # noqa: F401  menu 는 fixture

HEAD = ["Date", "Store", "Qty", "Memo"]
ROWS = [[f"2026-01-0{d}", s, d * 10 + i, f"memo {d}{s}"] for d in (1, 2, 3) for i, s in enumerate(("North", "South", "West"))]


def _write(path, rows):
    if path.suffix == ".xlsx":
        return _book(path, [HEAD, *rows])
    with open(path, "w", encoding="utf-8", newline="") as f:
        if path.suffix == ".csv":
            csv.writer(f).writerows([HEAD, *rows])
        else:
            json.dump([dict(zip(HEAD, r)) for r in rows], f)
    return str(path)


def _pick_headers(view, side, cols):
    t = view.panels[side].table
    sel = QItemSelection()
    for c in cols:
        sel.select(t.model().index(0, c), t.model().index(t.model().rowCount() - 1, c))
    t.selectionModel().select(sel, QItemSelectionModel.ClearAndSelect)


@pytest.mark.parametrize("ext_a, ext_b", [("xlsx", "xlsx"), ("csv", "xlsx"), ("json", "xlsx"),
                                          ("csv", "csv"), ("json", "json")])
def test_two_headers_to_a_saved_file_and_back(win, tmp_path, menu, ext_a, ext_b):  # noqa: F811
    # B 는 역순이고 값 하나가 다르고, 한 행이 없고, 한 행이 더 있다
    there = [r[:] for r in ROWS[::-1] if r[:2] != ["2026-01-02", "West"]]
    next(r for r in there if r[:2] == ["2026-01-03", "South"])[2] = 777
    there.append(["2026-01-04", "North", 1, "only B"])
    pair = _write(tmp_path / f"a.{ext_a}", ROWS), _write(tmp_path / f"b.{ext_b}", there)
    v = _settle(win.open_file_compare(*pair))
    assert v._key_cols == (0,) and v._dropped           # 날짜만으로는 겹친다

    _pick_headers(v, "a", (0, 1))
    assert "키 열로 설정  [A, B열]" in menu(v, "a", 1, pick="키 열로 설정")
    _settle(v)
    assert _parts(v)[:2] == ["키: 1행 A, B열", "수정된 셀 1개 · 새 행 1개 · 삭제된 행 1개"]
    assert v._key_cols == (0, 1) and not v._dropped and not v._by_content
    (cell,) = [(r, c) for r, c in _changed(v) if v._diff_matrix[r][c][0] == "modified"]
    assert v._diff_matrix[cell[0]][cell[1]][1:] == ("31", "777")

    if ext_b == "xlsx":
        gone = next(r for r, row in enumerate(v._diff_matrix) if [x[1] for x in row[:2]] == ["2026-01-02", "West"])
        t = v.panel_a.table
        sel = QItemSelection(t.model().index(gone, 0), t.model().index(gone, 3))
        sel.select(t.model().index(*cell), t.model().index(*cell))
        t.selectionModel().select(sel, QItemSelectionModel.ClearAndSelect)
        v._stage_selected(DIR_A2B)
        assert len(v._staged) == 5
        v._save_staged("b")
        assert _wait(lambda: "저장 후 다시 비교함" in v.status.currentMessage()) and _settle(v)
        assert {v._diff_matrix[r][c][0] for r, c in _changed(v)} == {"added"} and v._key_cols == (0, 1)
        got = [[str(x) for x in r] for r in openpyxl.load_workbook(pair[1]).active.iter_rows(values_only=True)]
        want = [[str(x) for x in r] for r in [HEAD, *there, ROWS[5]]]
        want[1 + there.index(next(r for r in there if r[2] == 777))][2] = "31"
        assert got == want                               # 고친 셀 하나와 끝에 붙은 행 말고는 그대로다

    was = [row for row in v._diff_matrix if any(x[0] != STATUS_SAME for x in row)]
    assert _entries(v) == [[0, [0, 1], ["Date", "Store"]]] * 2
    win.close()
    again = MainWindow()                                 # 앱을 새로 연 것 — 기억은 파일에서만 온다
    try:
        again.resize(1100, 600)
        again.show()
        v = _settle(again.open_file_compare(*pair))
        assert v._key_cols == (0, 1) and "키 열: A, B" in _parts(v)
        assert [row for row in v._diff_matrix if any(x[0] != STATUS_SAME for x in row)] == was
    finally:
        again.close()
        again.deleteLater()
