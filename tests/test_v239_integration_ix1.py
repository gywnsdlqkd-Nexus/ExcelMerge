# -*- coding: utf-8 -*-
"""v239 통합 — 겹치거나 빈 키 · 오류 칸 · 결과 없는 수식 · 서식만 있는 칸이 한 표에 섞였을 때.

합성 데이터만 쓰고, 실제 화면·워커·파일 경로로 돈다(화면 없이).
"""
import random
import time

import openpyxl
import pytest
from openpyxl.styles import PatternFill
from PyQt5.QtWidgets import QApplication, QMessageBox

from excelmerge.constants import DIR_A2B, DIR_B2A, STATUS_SAME
from excelmerge.loaders import clear_values_cache

RED = "00FF0000"


class E(str):
    """시험용 — 오류 칸."""


def _xlsx(path, rows, fills=()):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    for r, row in enumerate(rows, 1):
        for c, v in enumerate(row, 1):
            if v is None:
                continue
            cell = ws.cell(r, c, v)
            if isinstance(v, E):
                cell.data_type = "e"
    for r, c in fills:
        ws.cell(r + 1, c + 1).fill = PatternFill("solid", fgColor=RED)
    wb.save(str(path))
    return str(path)


def _cells(path):
    """[[(종류, 값, 색칠)]] — 끝의 빈 칸 · 빈 행은 뺀다."""
    wb = openpyxl.load_workbook(path)
    out = []
    for row in wb["Data"].iter_rows():
        cs = [((c.data_type if c.value is not None else ""), c.value, c.fill.patternType == "solid") for c in row]
        while cs and cs[-1] == ("", None, False):
            cs.pop()
        out.append(cs)
    wb.close()
    while out and not out[-1]:
        out.pop()
    return out


def _wait(pred, timeout=25.0):
    end = time.time() + timeout
    while time.time() < end:
        QApplication.instance().processEvents()
        if pred():
            return True
        time.sleep(0.002)
    return bool(pred())


@pytest.fixture
def win(qapp, monkeypatch):
    from excelmerge.main_window import MainWindow
    asked = []
    for name in ("information", "warning", "critical"):
        monkeypatch.setattr(QMessageBox, name, staticmethod(lambda *a, **k: QMessageBox.Ok))
    monkeypatch.setattr(QMessageBox, "question",
                        staticmethod(lambda *a, **k: asked.append((a[1], a[2])) or QMessageBox.Yes))
    clear_values_cache()
    w = MainWindow()
    w.asked = asked
    w.show()
    yield w
    w.close()
    w.deleteLater()
    qapp.processEvents()
    clear_values_cache()


def _open(win, pa, pb):
    v = win.open_file_compare(pa, pb)
    assert _wait(lambda: v._diff_matrix and v.status.currentMessage().startswith("비교 완료")), v.status.currentMessage()
    return v


def _set_key(v, col):
    for t in (v.panel_a.table, v.panel_b.table):
        t.set_key_col(col)
    v._on_key_col_changed(col)
    assert _wait(lambda: v.status.currentMessage().startswith("키:")), v.status.currentMessage()


def _stage(v, cells, direction):
    v.panel_a.table.get_selected_cells, v.panel_b.table.get_selected_cells = (lambda: set(cells)), set
    try:
        v._stage_selected(direction)
    finally:
        del v.panel_a.table.get_selected_cells, v.panel_b.table.get_selected_cells


def _save(v, side):
    v._save_staged(side)
    assert _wait(lambda: not v._saving_now() and v._post_save_carry is None
                 and v.status.currentMessage().startswith("비교 완료")), v.status.currentMessage()


def _changed(v):
    return {(r, c) for r, row in enumerate(v._diff_matrix) for c, x in enumerate(row) if x[0] != STATUS_SAME}


# ── 머리글에 같은 이름의 열이 여럿일 때의 키 ──────────────────────────────────

HEAD = ["No", "Item", "Item", "Qty"]
STOCK_A = [HEAD, [1, "p", "x1", 5], [2, "p", "x2", 6], [3, "q", "x3", 7]]
STOCK_B = [HEAD, [1, "p", "x1", 5], [2, "p", "x2", 66], [3, "q", "x3", 77]]


def test_the_key_stays_on_the_second_column_of_the_same_name_after_saving(win, tmp_path):
    """이름만 보고 첫 'Item' 으로 옮기면 키가 바뀌어 남은 병합 준비가 말없이 풀렸다."""
    v = _open(win, _xlsx(tmp_path / "a.xlsx", STOCK_A), _xlsx(tmp_path / "b.xlsx", STOCK_B))
    _set_key(v, 2)
    _stage(v, {(2, 3)}, DIR_A2B)
    _stage(v, {(3, 3)}, DIR_B2A)
    _save(v, "b")
    assert v._key_col == 2
    assert v._staged == {(3, 3): DIR_B2A}
    _save(v, "a")
    assert v._key_col == 2 and not _changed(v)


def test_the_key_still_follows_its_name_when_a_column_is_inserted(win, tmp_path):
    a, b = _xlsx(tmp_path / "a.xlsx", STOCK_A), _xlsx(tmp_path / "b.xlsx", STOCK_B)
    v = _open(win, a, b)
    _set_key(v, 3)
    for p, rows in ((a, STOCK_A), (b, STOCK_B)):
        _xlsx(p, [[r[0], "New" if i == 0 else i, *r[1:]] for i, r in enumerate(rows)])
    clear_values_cache()
    v._on_refresh_shortcut()
    assert _wait(lambda: v.status.currentMessage().startswith("비교 완료") and len(v._diff_matrix[0]) == 5)
    assert v._key_col == 4          # Qty


def test_three_file_key_memory_keeps_the_second_column_of_the_same_name(win, tmp_path):
    p = [_xlsx(tmp_path / f"{k}.xlsx", rows) for k, rows in (("l", STOCK_B), ("m", STOCK_A), ("r", STOCK_A))]

    def ready(v):
        assert _wait(lambda: not v._computing and v._matrix and v.status.currentMessage().startswith(("비교 완료", "키:")))
        return v
    v = ready(win.open_merge3(*p))
    v._on_key_col_changed(2)
    ready(v)
    assert v._key_col == 2
    v._on_refresh_shortcut()
    v._computing = True          # 다시 읽어 비교한 결과를 기다린다
    assert ready(v)._key_col == 2


def test_decisions_that_cannot_be_carried_over_are_announced(win, tmp_path):
    """저장 뒤 다시 비교한 키가 달라져 이어 붙일 수 없으면 풀린 개수를 알린다."""
    v = _open(win, _xlsx(tmp_path / "a.xlsx", STOCK_A), _xlsx(tmp_path / "b.xlsx", STOCK_B))
    _stage(v, {(2, 3)}, DIR_A2B)
    _stage(v, {(3, 3)}, DIR_B2A)
    real = v._apply_remembered_key_name

    def moved():
        real()
        v._key_col = 3
        return True
    v._apply_remembered_key_name = moved
    _save(v, "b")
    assert not v._staged and "병합 준비 1개 해제됨" in v.status.currentMessage(), v.status.currentMessage()


# ── 무작위 표 — 준비한 칸만 바뀌고 나머지는 그대로 ────────────────────────────

VALUES = [0, 1, 2.5, -3, "Tee", "Kaffee", "차", "007", " pad ", "#N/A", True, None, E("#N/A"), E("#REF!")]


def _table(rnd, n):
    keys = [rnd.choice(["A1", "a1", "B2", "C3", "C3", "D4", None, E("#N/A"), f"id{i}"]) for i in range(n)]
    return [[k, rnd.choice(VALUES), rnd.choice(VALUES), f"={rnd.randint(1, 9)}*3" if rnd.random() < .3 else i]
            for i, k in enumerate(keys)]


def _side(rnd, base):
    out = []
    for row in base:
        x = rnd.random()
        if x < .12:
            continue
        if x > .9:
            out.append([rnd.choice(["A1", "C3", "neu", None]), rnd.choice(VALUES), "new", 1])
        out.append([row[0]] + [rnd.choice(VALUES) if rnd.random() < .15 else v for v in row[1:]])
    return out


@pytest.mark.parametrize("seed", range(40))
def test_random_merge_changes_only_what_was_staged(win, tmp_path, seed):
    rnd = random.Random(seed)
    base = _table(rnd, rnd.randint(4, 12))
    head = ["Key", "Value", E("#REF!") if seed % 5 == 0 else "Memo", "Calc"]
    pa, pb = (_xlsx(tmp_path / f"{k}.xlsx", [head] + _side(rnd, base) + [["end", "z", "z", 1]],
                    {(rnd.randint(1, 5), rnd.randint(0, 5)) for _ in range(3)}) for k in "ab")
    before = {"a": _cells(pa), "b": _cells(pb)}
    v = _open(win, pa, pb)
    direction, src, tgt, path, other = rnd.choice([(DIR_A2B, 0, 1, pb, pa), (DIR_B2A, 1, 0, pa, pb)])
    side = "ab"[tgt]
    changed = _changed(v)
    whole = {r for r, _c in changed if None in v._diff_row_meta[r] and rnd.random() < .5}
    pick = {(r, c) for r, c in changed
            if r in whole or (None not in v._diff_row_meta[r] and rnd.random() < .5)}
    if not pick:
        pytest.skip("고른 칸 없음")
    _stage(v, pick, direction)
    assert set(v._staged) == pick

    at = lambda rows, r, c: rows[r][c] if r < len(rows) and c < len(rows[r]) else ("", None, False)
    source, target = before["ab"[src]], before[side]
    # 서식은 값과 함께 가져온다. 결과가 없는 수식은 빈 셀로 들어온다(저장 전에 묻는다)
    put = lambda s: ("", None) if s[0] == "f" else s[:2]
    want = {(r, c): x for r, row in enumerate(target) for c, x in enumerate(row)}
    drop, add, blanked, emptied = set(), [], 0, set()
    for r in sorted({r for r, _c in pick}):
        s, t = v._diff_row_meta[r][src], v._diff_row_meta[r][tgt]
        if s is None:
            drop.add(t)
        elif t is None:
            row = [at(source, s, c) for c in range(4)]
            blanked += sum(x[0] == "f" for x in row)
            add.append([put(x) for x in row])
        else:
            for c in [c for rr, c in pick if rr == r]:
                x = at(source, s, c)
                blanked += x[0] == "f"
                want[t, c] = (*put(x), x[2])
                if not put(x)[0]:
                    emptied.add((t, c))      # 비운 칸에 남는 서식은 여기서 정하지 않는다
    height = max(r for r, _c in want) + 1
    kept = [r for r in range(height) if r not in drop]
    rows = [[want.get((r, c), ("", None, False)) for c in range(6)] for r in kept]
    _save(v, side)

    got = _cells(path)
    got = [r + [("", None, False)] * (6 - len(r)) for r in got]
    for i, r in enumerate(kept[:len(got)]):
        for c in range(6):
            if (r, c) in emptied and not got[i][c][0]:
                rows[i][c] = got[i][c]
    last = max(i for i, r in enumerate(rows) if any(x[0] for x in r)) + 1
    assert got[:last] == rows[:last]
    assert [[x[:2] for x in r[:4]] for r in got[last:last + len(add)]] == add
    assert not any(x[0] for r in got[last + len(add):] for x in r)
    assert _cells(other) == before["ab"[src]]
    asked = [text for title, text in win.asked if title == "계산 결과가 없는 수식"]
    assert len(asked) == (blanked > 0)
    if blanked:
        assert f"수식 {blanked}개" in asked[0]
