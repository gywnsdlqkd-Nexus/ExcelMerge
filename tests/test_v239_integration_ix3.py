# -*- coding: utf-8 -*-
"""v239 합친 뒤 검토 — 상태바 안내, 다시 비교 중의 병합 준비, 자체 점검. 합성 데이터만 쓴다."""
import time

import openpyxl
import pytest
from PyQt5.QtCore import QItemSelectionModel
from PyQt5.QtWidgets import QApplication, QMessageBox

from excelmerge import merge_notes, selfcheck
from excelmerge.constants import DIR_A2B
from excelmerge.main_window import MainWindow
from excelmerge.statusbar import StatusBar


def _wait(pred, sec=30):
    end = time.time() + sec
    while time.time() < end:
        QApplication.processEvents()
        if pred():
            return True
        time.sleep(0.005)
    return False


def _book(path, sheets):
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
    for k in ("information", "warning", "critical", "question"):
        monkeypatch.setattr(QMessageBox, k, staticmethod(lambda *a, **k: QMessageBox.Ok))
    w = MainWindow()
    w.show()
    yield w
    w.close()
    w.deleteLater()


def _open(win, a, b):
    v = win.open_file_compare(a, b)
    assert _wait(lambda: v._diff_matrix and v.status.currentMessage().startswith("비교 완료"))
    return v


def _stage(v, r, c):
    t = v.panel_a.table
    t.selectionModel().select(t.model().index(r, c), QItemSelectionModel.ClearAndSelect)
    v._stage_selected(DIR_A2B)


HEAD = ["Réf", "Ville", "Prix"]


def test_warnings_come_first_in_the_status_bar(win, tmp_path):
    """좁은 창에서는 문구 뒤쪽이 잘린다 — ⚠ 안내가 열 · 제외 안내보다 앞에 온다."""
    rows = [[f"P{i % 3}" if i < 6 else f"P{i}", "Lyon", i] for i in range(12)]
    a = _book(tmp_path / "a.xlsx", {"S": [[*HEAD, "Total"]] + [[*r, "=1+1"] for r in rows]})
    b = _book(tmp_path / "b.xlsx", {"S": [["Réf", "Zone", "Ville", "Prix", "Total"]]
                                    + [[r[0], "z", *r[1:], "=1+1"] for r in rows]})
    v = _open(win, a, b)
    parts = [p.strip() for p in v.status.currentMessage().split("  | ")][1:]
    marks = [p.startswith("⚠") for p in parts]
    assert sum(marks) == 2 and marks == sorted(marks, reverse=True), parts
    assert any("중복되거나 비어 있는 행" in p for p in parts) and any("수식: A 파일 12개" in p for p in parts)
    assert any(p.startswith("열 이름 기준 비교") for p in parts), parts


def test_order_notes_keeps_every_note():
    assert merge_notes.order_notes("  | 가", "", "  | ⚠ 나  | 다", "  | ⚠ 라") == "  | ⚠ 나  | ⚠ 라  | 가  | 다"
    assert merge_notes.order_notes("", "") == ""


def test_status_bar_tooltip_holds_the_whole_text(qapp):
    bar = StatusBar()
    bar.showMessage('찾기: "<b>x"  | ⚠ 둘째')
    assert bar.toolTip() == "<qt>찾기: &quot;&lt;b&gt;x&quot;<br>⚠ 둘째</qt>"
    bar.clearMessage()
    assert bar.toolTip() == ""


def test_returning_to_a_sheet_repeats_the_warning(win, tmp_path):
    """병합 준비를 둔 채 다른 시트를 보고 돌아와도 내용으로 맞춘 행의 안내가 남는다."""
    def rows(x):
        return [HEAD, ["P1", "Lyon", 1], ["P1", "Nice", 2], ["P2", "Metz", x]]
    v = _open(win, _book(tmp_path / "a.xlsx", {"S": rows(3), "T": rows(3)}),
              _book(tmp_path / "b.xlsx", {"S": rows(4), "T": rows(3)}))
    _stage(v, 3, 2)
    assert len(v._staged) == 1
    v.sheet_tabs.setCurrentIndex(1)
    assert _wait(lambda: v._diff_matrix and v.status.currentMessage().startswith("비교 완료"))
    v.sheet_tabs.setCurrentIndex(0)
    msg = v.status.currentMessage()
    assert "병합 준비 셀 1개 유지됨" in msg and "⚠ 키가 중복되거나 비어 있는 행 2개" in msg, msg


def test_nothing_is_staged_while_the_key_change_is_being_compared(win, tmp_path):
    """키를 바꾼 뒤 결과가 오기 전에는 화면이 옛 표다 — 그때 준비하면 새 표의 다른 행에 붙었다."""
    rows = [[f"P{i}", f"V{i % 4}", i] for i in range(3000)]
    other = [list(r) for r in reversed(rows)]
    other[2][2] = -1
    v = _open(win, _book(tmp_path / "a.xlsx", {"S": [HEAD, *rows]}),
              _book(tmp_path / "b.xlsx", {"S": [HEAD, *other]}))
    r = next(i for i, row in enumerate(v._diff_matrix) if row[2][0] != "same")
    v._on_key_col_changed(1)
    _stage(v, r, 2)
    assert not v._staged and "비교 중입니다" in v.status.currentMessage()
    assert _wait(lambda: v.status.currentMessage().startswith("키:"))
    r = next(i for i, row in enumerate(v._diff_matrix) if row[2][0] != "same")
    _stage(v, r, 2)
    assert v._staged                                  # 끝나면 다시 받는다


def test_selfcheck_accepts_the_uncached_formula_question(qapp, tmp_path):
    """결과가 없는 수식이 든 파일로도 자체 점검이 끝까지 간다 — '아니요' 로 답해 저장이 취소되고 실패했다."""
    rows = [[f"P{i}", "Lyon", i] for i in range(6)]
    a = _book(tmp_path / "a.xlsx", {"S": [HEAD, *([*r[:2], "=1+1"] if i == 2 else r for i, r in enumerate(rows))]})
    b = _book(tmp_path / "b.xlsx", {"S": [HEAD, *rows]})
    work = tmp_path / "work"
    work.mkdir()
    checks = selfcheck.run_checks(a, b, str(work), timeout=20)
    assert not [c for c in checks if not c["ok"]]
    assert {"B 가 저장됨", "3파일 저장 완료"} <= {c["name"] for c in checks}
