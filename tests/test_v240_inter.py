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
from PyQt5.QtCore import QEvent, QItemSelection, QItemSelectionModel, QPoint, Qt
from PyQt5.QtGui import QKeySequence, QMouseEvent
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
def win(qapp, no_leftover_windows, ask):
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


def _titled(win, tmp_path, files, height):
    """제목 줄 12개가 있는 같은 내용의 파일들을 연다 — 변경 한 칸."""
    a = [[f"Note {i}"] for i in range(12)] + ORDERS
    b = copy.deepcopy(a)
    b[20][3] = 5
    win.resize(1100, height)
    pa, pb = _book(tmp_path / "a.xlsx", a), _book(tmp_path / "b.xlsx", b)
    v = win.open_file_compare(pa, pb) if files == 2 else win.open_merge3(pb, pa, pa, "")
    assert _wait(lambda: _msg(v).startswith("비교 완료"))
    return v


@pytest.mark.parametrize("files", [2, 3])
def test_a_chosen_title_row_stays_visible_when_the_window_shrinks(win, tmp_path, files):
    """높은 창에서 고른 제목 줄이 창을 낮추면 접혀, 고른 칸이 화면에서 사라졌다."""
    v = _titled(win, tmp_path, files, 900)
    v.find_edit.setText("Note 3")
    v._goto_find(+1)
    assert all(rows == list(range(13)) for rows in _band_rows(v))
    for h in (460, 900, 440):
        win.resize(1100, h)
        QApplication.processEvents()
        assert all(3 in rows for rows in _band_rows(v)), (h, _band_rows(v))


def _drag(table, start, path):
    """table 의 고정 띠나 본체의 칸들을 누른 채 지나간다 — 칸마다 그때 보이는 자리를 다시 찾는다."""
    def at(r):
        view = table if r > table.frozen_rows() - 1 else table._freeze.top
        return view.viewport().mapToGlobal(QPoint(5, view.rowViewportPosition(r) + 5))
    src = (table if start >= table.frozen_rows() else table._freeze.top).viewport()

    def send(kind, gp, button, held_):
        QApplication.sendEvent(src, QMouseEvent(kind, src.mapFromGlobal(gp), gp, button, held_, Qt.NoModifier))
    gp = at(start)
    send(QEvent.MouseButtonPress, gp, Qt.LeftButton, Qt.LeftButton)
    for r in path:
        gp = at(r) if isinstance(r, int) else r
        send(QEvent.MouseMove, gp, Qt.NoButton, Qt.LeftButton)
    send(QEvent.MouseButtonRelease, gp, Qt.LeftButton, Qt.NoButton)


@pytest.mark.parametrize("files", [2, 3])
def test_dragging_out_of_a_revealed_title_row_and_back_keeps_the_panels_aligned(win, tmp_path, files):
    """끄는 동안의 선택은 한 패널에만 있다 — 본문까지 끌었다 돌아오면 그 패널의 띠만 다른 줄을 보였다."""
    v = _titled(win, tmp_path, files, 460)
    v.find_edit.setText("Note 1")
    v._goto_find(+1)
    shown = _band_rows(v)
    assert shown[0][0] == 1 and len(shown[0]) > 1 and shown.count(shown[0]) == len(shown)
    t = v._nav_tables()[0]
    body = next(r for r in range(t.frozen_rows(), t.model().data_rows) if not t.isRowHidden(r))
    _drag(t, 2, [body, 2])
    rows = _band_rows(v)
    assert rows.count(rows[0]) == len(rows), rows
    _drag(t, 2, [body])
    assert all(12 in rows and 1 not in rows for rows in _band_rows(v)), "본문까지 골랐으면 머리글이 돌아온다"


def test_the_key_column_follows_a_row_made_taller_at_the_end(win, tmp_path):
    """맨 아래에서 행을 높이면 키 열의 스크롤 범위가 아직 옛값이라, 키가 옆 행에 걸쳐 보였다."""
    a = [["Id", "Name"]] + [[f"k{i}", f"n{i}"] for i in range(80)]
    b = copy.deepcopy(a)
    b[5][1] = "x"
    v = win.open_file_compare(_book(tmp_path / "a.xlsx", a), _book(tmp_path / "b.xlsx", b))
    assert _wait(lambda: _msg(v).startswith("비교 완료"))
    v.diff_only_btn.setChecked(False)
    t = v.panel_a.table
    t.verticalScrollBar().setValue(t.verticalScrollBar().maximum())
    QApplication.processEvents()
    for h in (31, 43, 60):
        t.verticalHeader().resizeSection(t.rowAt(t.viewport().height() - 60), h)
        for table in v._nav_tables():
            assert table._freeze.left.verticalScrollBar().value() == table.verticalHeader().offset(), h


# ── 자동 병합과 제목 줄 ──────────────────────────────────────────────────────

@pytest.mark.parametrize("stays", [True, False])
def test_auto_merge_keeps_the_title_when_a_column_was_added_in_front(win, tmp_path, stays):
    """왼쪽이 맨 앞에 열을 더해 다시 내보내면 제목은 A열에 그대로 있다 — 표의 열 짝으로 견주면 '제목을 지움' 이 되어
    자동 병합이 제목과 작성일을 지웠다. Excel 에서 열을 끼워 제목도 함께 밀렸으면 고친 제목은 그대로 가져온다."""
    base = [["Orders of May"], ["Date", "2024-05-01"], []] + ORDERS
    if stays:
        left = copy.deepcopy(base[:3]) + [["Memo"] + r if i == 0 else ["m"] + r for i, r in enumerate(ORDERS)]
    else:
        left = [["Orders of June"]] + base[1:3] + ORDERS
        left = [([""] if i < 3 else ["Memo"] if i == 3 else ["m"]) + r for i, r in enumerate(left)]
    left[6][4] = 999
    m = _book(tmp_path / "m.xlsx", base)
    v = win.open_merge3(_book(tmp_path / "l.xlsx", left), m, m, str(tmp_path / "res.xlsx"))
    assert _wait(lambda: v._staged)
    assert v._key_row == 3 and v._auto_risk == ""
    got = {(r, v._col_meta3[c][1]) for r, c in v._staged}
    assert got == ({(6, 3)} if stays else {(0, 0), (6, 3)})


def test_auto_merge_takes_a_group_name_when_the_other_side_added_a_group():
    """두 줄 머리글에서 왼쪽이 끝에 새 묶음을 더하거나 열 이름만 바꿔도 묶음 줄이 '제자리에 남은 제목' 이 되어,
    오른쪽만 고친 묶음 이름이 안내 없이 자동 병합에서 빠졌다. 제자리에 남은 제목은 그대로 뺀다."""
    from excelmerge.diff3_engine import SRC_RIGHT, auto_merge_plan, compute_diff3, match_columns3
    base = [["", "2023", "", "2024", ""], ["Region", "Plan A", "Real A", "Plan B", "Real B"]]
    base += [[f"R{i}", f"{i}1", f"{i}2", f"{i}3", f"{i}4"] for i in range(1, 7)]
    right = copy.deepcopy(base)
    right[0][3] = "2024 est."

    def plan(left):
        cols, skip = match_columns3(left, base, right, 1), set()
        key = next(c for c, t in enumerate(cols) if t[1] == 0)
        matrix, meta = compute_diff3(left, base, right, key, 1, cols, skip)
        return {(r, cols[c][1]): s for (r, c), s in auto_merge_plan(matrix, meta, skip).items() if None not in cols[c]}
    more = [r + x for r, x in zip(base, [["2025", ""], ["Plan C", "Real C"]] + [["7", "8"]] * 6)]
    renamed = copy.deepcopy(base)
    renamed[1][1] = "Budget"
    for left in (more, renamed):
        assert plan(left).get((0, 3)) == SRC_RIGHT
    stayed = [base[0] + [""]] + [["m"] + r for r in base[1:]]
    assert not any(r == 0 for r, _c in plan(stayed))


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
    assert v._save_waiting is not None and win.status._bar.isVisible()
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
    notes = lambda: _msg(v).split("  | ")[2:]        # 요약 · 충돌 뒤의 안내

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
