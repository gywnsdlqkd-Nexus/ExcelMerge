# -*- coding: utf-8 -*-
"""v240 의 새 기능을 함께 쓸 때 — 자동 머리글 · 변경 이동 · 저장 질문 · 외부 변경 · 업데이트. 합성 데이터만 쓴다."""
import copy
import os
import re
import threading
import time
import zipfile

import openpyxl
import pytest
from PyQt5.QtCore import QItemSelection, QItemSelectionModel, Qt
from PyQt5.QtGui import QKeySequence
from PyQt5.QtTest import QTest
from PyQt5.QtWidgets import QApplication, QMessageBox, QShortcut

from excelmerge.constants import DIR_A2B
from excelmerge.loaders import clear_values_cache, load_values_any
from excelmerge.main_window import MainWindow


def _wait(pred, sec=20):
    end = time.time() + sec
    while time.time() < end:
        QApplication.processEvents()
        if pred():
            return True
        time.sleep(0.005)
    return bool(pred())


def _book(path, sheets, formulas=None):
    """formulas = {(시트 번호, 셀): 수식} — 저장된 계산 결과는 그 칸의 값이다."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, rows in (sheets if isinstance(sheets, dict) else {"Sheet": sheets}).items():
        ws = wb.create_sheet(name)
        for r in rows:
            ws.append(r)
    wb.save(str(path))
    if formulas:
        with zipfile.ZipFile(path) as z:
            parts = {n: z.read(n) for n in z.namelist()}
        for (i, ref), f in formulas.items():
            n = f"xl/worksheets/sheet{i}.xml"
            parts[n] = re.sub(rf'(<c r="{ref}"[^>]*>)'.encode(), rf"\1<f>{f}</f>".encode(), parts[n], count=1)
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for n, d in parts.items():
                z.writestr(n, d)
    return str(path)


def _values(path, sheet="Sheet"):
    clear_values_cache()
    return load_values_any(str(path), None, sheet)


class _Ask:
    """질문 창의 답(yes)과 뜬 창의 기록. during 을 두면 창이 떠 있는 동안 한 번 부른다."""

    def __init__(self):
        self.yes, self.log, self.during = True, [], None

    def show(self, _p, title, text, *_a, **_k):
        self.log.append((title, text))
        call, self.during = self.during, None
        if call:
            call()
        return QMessageBox.Yes if self.yes else QMessageBox.No

    def titles(self):
        return [t for t, _x in self.log]


@pytest.fixture
def ask(monkeypatch):
    a = _Ask()
    for kind in ("question", "information", "warning", "critical"):
        monkeypatch.setattr(QMessageBox, kind, staticmethod(a.show))
    return a


@pytest.fixture
def win(qapp, ask):
    w = MainWindow()
    w.resize(1100, 700)
    w.show()
    yield w
    ask.yes, ask.during = True, None
    w.close()
    w.deleteLater()
    qapp.processEvents()


@pytest.fixture
def held(monkeypatch):
    """3파일의 수식 위치 읽기를 시험이 풀어 줄 때까지 붙든다."""
    from excelmerge import diff3_workers
    gate, real = threading.Event(), diff3_workers.load_formula_flags_any
    monkeypatch.setattr(diff3_workers, "load_formula_flags_any", lambda *a: (gate.wait(20), real(*a))[1])
    yield gate
    gate.set()


def _msg(v):
    return v.status.currentMessage()


def _key(v, seq):
    hit, = [s for s in v.findChildren(QShortcut) if s.parent() is v and s.key() == QKeySequence(seq)]
    hit.activated.emit()
    QApplication.processEvents()
    return _msg(v)


def _pick(table, cells):
    sel = QItemSelection()
    for r, c in cells:
        i = table.model().index(r, c)
        sel.select(i, i)
    table._move_current_cell(*cells[-1])
    table.selectionModel().select(sel, QItemSelectionModel.ClearAndSelect)


ORDERS = [["Order", "Customer", "Qty", "Amount"]] + [[f"o{i}", f"C{i}", i, i * 10] for i in range(1, 13)]


# ── 접힌 제목 줄로 이동 ──────────────────────────────────────────────────────

def _band_rows(v):
    """패널마다 고정 띠에 실제로 보이는 행."""
    out = []
    for fc in v._freeze.values():
        view = fc.corner
        out.append([r for r in range(fc._n_rows)
                    if view.visualRect(view.model().index(r, 0)).intersects(view.viewport().rect())])
    return out


@pytest.mark.parametrize("files", [2, 3])
def test_a_change_in_a_folded_title_row_is_shown(win, tmp_path, files):
    """낮은 창에서는 제목 줄이 접힌다 — 변경 이동 · 찾기가 그 줄에 서도 화면에는 아무 표시가 없었다."""
    a = [[f"Note {i}"] for i in range(12)] + ORDERS
    b = copy.deepcopy(a)
    b[1][0], b[5][0], b[12][2], b[20][3] = "Note 1b", "Note 5b", "Count", 5
    win.resize(1100, 460)
    pa, pb = _book(tmp_path / "a.xlsx", a), _book(tmp_path / "b.xlsx", b)
    v = win.open_file_compare(pa, pb) if files == 2 else win.open_merge3(pb, pa, pa, "")
    assert _wait(lambda: _msg(v).startswith("비교 완료"))
    folded = _band_rows(v)
    assert all(12 in rows and 5 not in rows for rows in folded), folded
    for r in (1, 5):
        _key(v, "Alt+Down")
        assert all(r in rows for rows in _band_rows(v)), _band_rows(v)
    v._stage_selected(DIR_A2B if files == 2 else "l>b")
    assert all(5 in rows for rows in _band_rows(v)), "준비한 색이 보여야 한다"
    for r in (12, 20):                                       # 머리글 · 본문으로 가면 머리글이 다시 보인다
        _key(v, "Alt+Down")
        assert _band_rows(v) == folded
    v.find_edit.setText("Note 3")
    v._goto_find(+1)
    shown = _band_rows(v)
    assert all(3 in rows for rows in shown)
    for r in shown[0]:
        _pick(v._nav_tables()[0], [(r, 0)])
        assert _band_rows(v) == shown, "보이는 줄을 클릭하면 띠는 움직이지 않는다"
    QTest.keyClick(v._nav_tables()[0], Qt.Key_Down, Qt.ControlModifier)
    assert _band_rows(v) == folded, "한 패널에서 방향키로 나가도 두 패널이 함께 돌아온다"


# ── 수식 위치를 기다리는 3파일 저장 ──────────────────────────────────────────

def _waiting(win, tmp_path):
    base = copy.deepcopy(ORDERS)
    left, right = copy.deepcopy(base), copy.deepcopy(base)
    left[1][3], left[2][2], right[2][2] = 77, 88, 99         # D2 는 왼쪽만, C3 은 충돌
    f = {(1, "D2"): "C2*10"}
    res = str(tmp_path / "res.xlsx")
    v = win.open_merge3(_book(tmp_path / "l.xlsx", left), _book(tmp_path / "m.xlsx", base, f),
                        _book(tmp_path / "r.xlsx", right, f), res)
    assert _wait(lambda: v._staged)
    v._save()
    assert v._save_waiting is not None and v.status._bar.isVisible()
    return v, res


def test_closing_a_tab_while_its_save_waits_clears_the_status_bar(win, ask, tmp_path, held):
    v, res = _waiting(win, tmp_path)
    win._new_tab()
    held.set()
    win._close_tab(win.tabs.indexOf(v))
    assert win.tabs.indexOf(v) < 0
    assert not win.status._bar.isVisible(), "닫은 탭의 진행 막대가 남았다"
    assert "확인하는 중" not in win.status.currentMessage()
    assert not os.path.exists(res)


def test_an_update_waits_for_a_save_that_is_about_to_ask(win, ask, tmp_path, held, monkeypatch):
    from excelmerge import updater
    started = []
    monkeypatch.setattr(updater, "apply_update", lambda p: started.append(p) or True)
    monkeypatch.setattr(QApplication, "quit", staticmethod(lambda: None))
    monkeypatch.setitem(updater._ready, "path", "Setup.exe")
    v, res = _waiting(win, tmp_path)
    updater._install(win, "Setup.exe")
    _wait(lambda: False, 0.5)
    assert not ask.log and not started, "저장을 시작했는데 저장하지 않고 설치할지 물었다"
    held.set()
    assert _wait(lambda: started)
    assert ask.titles() == ["포함되지 않는 변경 내용", "저장 완료"]
    assert _values(res)[1][3] == "77"


# ── 저장 질문 ────────────────────────────────────────────────────────────────

def _with_ref_break(win, tmp_path, files):
    """o3 행을 지우면 Sum!A2 가 #REF! 가 되는 병합 준비 → (뷰, 저장할 파일, 저장 함수)."""
    total = [["Total"], [30]]
    a = _book(tmp_path / "a.xlsx", {"Sheet": [r for r in ORDERS if r[0] != "o3"], "Sum": total})
    b = _book(tmp_path / "b.xlsx", {"Sheet": ORDERS, "Sum": total}, {(2, "A2"): "Sheet!D4"})
    v = win.open_file_compare(a, b) if files == 2 else win.open_merge3(a, b, b, "")
    assert _wait(lambda: _msg(v).startswith("비교 완료"))
    matrix = v._diff_matrix if files == 2 else v._matrix
    r, = [r for r, row in enumerate(matrix) if row[0][2] == "o3" and row[0][1] == ""]
    _pick(v.panel_b.table, [(r, 0)])
    v._stage_selected(DIR_A2B if files == 2 else "l>b")
    return v, b, (lambda: v._save_staged("b")) if files == 2 else v._save


@pytest.mark.parametrize("files", [2, 3])
def test_a_file_changed_while_the_save_question_is_open(win, ask, tmp_path, files):
    """저장은 막히는데 3파일은 상태바에 '저장 중...' 이 그대로 남았다."""
    v, b, save = _with_ref_break(win, tmp_path, files)
    before, t = open(b, "rb").read(), time.time_ns() + 5 * 10 ** 9
    ask.during = lambda: os.utime(b, ns=(t, t))
    save()
    assert _wait(lambda: "저장 중단" in ask.titles() and not v._saving_now())
    assert ask.titles() == ["수식 참조 오류", "저장 중단"]
    assert _msg(v) == "파일이 외부에서 변경되었습니다. 새로고침(F5)하세요."
    assert v._staged and open(b, "rb").read() == before and v.panel_b.save_btn.isEnabled()


# ── 저장을 묻는 동안 미뤄 둔 비교 ────────────────────────────────────────────

@pytest.mark.parametrize("files", [2, 3])
def test_a_file_opened_during_a_save_is_compared_after_the_question(win, ask, tmp_path, files):
    """저장 중에 다른 파일을 넣고 이어서 뜬 질문에 '예' 라고 하면, 저장은 막히고 새 파일은 비교되지 않았다."""
    v, b, save = _with_ref_break(win, tmp_path, files)
    c = _book(tmp_path / "c.xlsx", {"Sheet": ORDERS[:5], "Sum": [["Total"], [30]]})
    before = open(b, "rb").read()
    save()
    (v.panel_a if files == 2 else v.panel_l).set_path(c)
    v._on_file_loaded("a" if files == 2 else "l", c)
    assert "완료되면 비교를 시작합니다" in _msg(v)
    assert _wait(lambda: "수식 참조 오류" in ask.titles())
    assert _wait(lambda: _msg(v).startswith("비교 완료"), 5), _msg(v)
    shown = v._raw_data["a"] if files == 2 else v._raw[0]
    assert len(shown) == 5, "새로 넣은 파일이 비교되지 않았다"
    assert open(b, "rb").read() == before


# ── 제목 줄이 있는 시트와 없는 시트 ──────────────────────────────────────────

def test_the_notes_of_a_three_file_sheet_come_back_with_it(win, tmp_path):
    """시트를 옮겼다 돌아오면 머리글 행과 '자동 병합 제외' 안내가 사라져, 자동 병합이 가능한 시트처럼 보였다."""
    titled = [["Orders of May"], ["Draft"], []] + ORDERS
    twice = [["Key", "Value"], ["a", 1], ["a", 2], ["b", 3]]
    lt, lw = copy.deepcopy(titled), copy.deepcopy(twice)
    lt[6][3], lw[1][1], lw[3][1] = 999, 8, 9
    base = _book(tmp_path / "m.xlsx", {"Orders": titled, "Twice": twice})
    v = win.open_merge3(_book(tmp_path / "l.xlsx", {"Orders": lt, "Twice": lw}), base, base, "")
    assert _wait(lambda: "머리글: 4행(자동)" in _msg(v) and v._sheet_check != "busy")
    notes = lambda: _msg(v).split("  | ")[1:]

    def stage():                                             # 준비가 있는 시트는 비교를 다시 하지 않고 되돌린다
        _key(v, "Alt+Down")
        v._stage_selected("l>b")
    first = notes()
    stage()
    _key(v, "Alt+PgDown")
    assert _wait(lambda: v._compared and not v._computing and v._current_sheet == "Twice")
    second = notes()
    assert "자동 병합 제외" in second[0] and "머리글:" not in _msg(v)
    stage()
    for seq, want in (("Alt+PgUp", first), ("Alt+PgDown", second), ("Alt+PgUp", first)):
        _key(v, seq)
        assert notes() == want and "병합 준비 1 " in _msg(v)
