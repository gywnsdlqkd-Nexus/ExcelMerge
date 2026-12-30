# -*- coding: utf-8 -*-
"""v243 — 3파일 화면의 '수식 포함': 저장 · 안내 · 저장한 뒤의 전환 · 저장 질문. 합성 데이터만 쓴다."""
import os
import zipfile

import openpyxl
import pytest
from PyQt5.QtCore import Qt
from PyQt5.QtTest import QTest

from excelmerge import diff3_view, diff3_workers
from excelmerge.compare_toolbar import FORMULA_TIP3
from excelmerge.diff3_view import ROLE_BASE, ROLE_LEFT, ROLE_RIGHT, _FORMULA_ONLY
from test_v239_cells import F, _book, _load, _select, _wait, ask, win  # noqa: F401  ask · win 은 fixture

HEAD = ["Room", "Nights", "Rate", "Total"]


def _stay(rows, sums="B{0}*C{0}", **at):
    """숙박 요금표 — [객실, 박, 요금] 마다 합계 수식을 붙인다. at = {객실: 다른 수식}(값은 그대로 계산해 둔다)."""
    return [HEAD] + [[room, n, rate, F(at.get(room, sums).format(i), n * rate)]
                     for i, (room, n, rate) in enumerate(rows, 2)]


BASE = [("R1", 1, 100), ("R2", 2, 100), ("R3", 3, 100)]
LEFT = [("R0", 5, 100), ("R1", 1, 100), ("R2", 4, 100), ("R3", 3, 100)]     # 맨 위에 한 행, R2 의 숙박 일수


def _trio(tmp_path, left, base, right=None, ext=".xlsx"):
    return [_book(tmp_path / (n + ext), s) for n, s in zip("lbr", (left, base, right or base))]


def _open(win, tmp_path, left, base, right=None, result=False):  # noqa: F811
    paths = _trio(tmp_path, left, base, right)
    v = win.open_merge3(*paths, str(tmp_path / "res.xlsx") if result else "")
    _settled(v)
    return (v, *paths)


def _settled(v):
    """비교와 뒤에서 도는 확인(값 외 차이 · 시트)까지 끝났다."""
    assert _wait(lambda: v._compared and not v._computing and v._notes is not None and v._notes_worker is None
                 and v._sheet_check != "busy" and v._sheet_notes_worker is None), v.status.currentMessage()


def _sheet(v, name):
    v.sheet_tabs.setCurrentIndex(v._sheet_names.index(name))
    _settled(v)


def _stage(v, cells, direction="l>b"):
    _select(v.panel_b.table, cells)
    v._stage_selected(direction)
    assert _wait(lambda: v._formulas.get(v._current_sheet))


def _save(v, ask, role=ROLE_BASE):  # noqa: F811
    """저장하고 완료 창의 글을 돌려준다."""
    ask.log.clear()
    v._save(role)
    assert _wait(lambda: not v._saving_now()), v.status.currentMessage()
    done, = ask.of("저장 완료")
    return done


def _formulas(path, sheet="Data"):
    """{좌표: 수식 글자} 와 저장된 값."""
    wb = openpyxl.load_workbook(path)
    out = {c.coordinate: c.value for row in wb[sheet].iter_rows() for c in row if c.data_type == "f"}
    wb.close()
    return out


def _msg(v):
    return v.status.currentMessage()


# ── 버튼 ─────────────────────────────────────────────────────────────────────

def test_the_button_is_off_and_sits_next_to_the_row_filter(win, tmp_path):  # noqa: F811
    v, *_ = _open(win, tmp_path, _stay(LEFT), _stay(BASE), result=True)
    b = v.formula_btn
    assert b.text() == "수식 포함" and b.toolTip() == FORMULA_TIP3 and b.isCheckable()
    assert b.isEnabled() and not b.isChecked(), "P4V 로 열어도 꺼져 있다"
    assert b.height() == 36 and b.focusPolicy() == Qt.NoFocus
    bar = v.layout().itemAt(0).layout()
    assert [bar.itemAt(i).widget() for i in range(2)] == [v.diff_only_btn, b]
    b.click()
    v._run_refresh()                               # 다시 읽는 동안은 끄고, 상태는 탭에 남는다
    assert not b.isEnabled() and b.isChecked()
    _settled(v)
    assert b.isEnabled() and b.isChecked() and v._formulas_on()
    win._new_tab()
    other = win.open_merge3(*_trio(tmp_path, _stay(LEFT), _stay(BASE)))
    _settled(other)
    assert other is not v and not other.formula_btn.isChecked()


def test_files_that_hold_no_formulas_do_not_turn_it_on(win, tmp_path):  # noqa: F811
    v, *_ = _open(win, tmp_path, _stay(LEFT), _stay(BASE))
    v.formula_btn.click()
    assert v._formulas_on()
    csv = []
    for n in "lbr":
        csv.append(str(tmp_path / (n + ".csv")))
        with open(csv[-1], "w", encoding="utf-8") as f:
            f.write("ID,V\n1,%s\n" % n)
    v.load3(*csv)
    assert _wait(lambda: v._compared)
    assert not v.formula_btn.isEnabled() and not v._formulas_on() and v._formula_sheets() is None


def test_it_cannot_change_while_saving_or_comparing(win, ask, tmp_path, monkeypatch):  # noqa: F811
    import threading
    gate = threading.Event()
    real = diff3_workers.write_merge3
    monkeypatch.setattr(diff3_workers, "write_merge3", lambda *a, **k: (gate.wait(20), real(*a, **k))[1])
    v, _l, b, _r = _open(win, tmp_path, _stay(LEFT), _stay(BASE))
    _stage(v, [(3, 1), (3, 3)])
    v.formula_btn.click()
    v._save(ROLE_BASE)
    assert v._saving_now() and not v.formula_btn.isEnabled()
    v.formula_btn.click()                          # 꺼진 버튼은 눌리지 않는다
    assert v.formula_btn.isChecked()
    gate.set()
    assert _wait(lambda: not v._saving_now() and ask.of("저장 완료"))
    assert v.formula_btn.isEnabled() and v._saved_mode == {ROLE_BASE: True} and _formulas(b)["D3"] == "=B3*C3"
    v._on_key_col_changed(1)
    assert v._computing and not v.formula_btn.isEnabled()
    _settled(v)
    assert v.formula_btn.isEnabled()


def test_it_cannot_change_while_a_save_question_is_prepared(win, ask, tmp_path, monkeypatch):  # noqa: F811
    import threading
    gate = threading.Event()
    real = diff3_workers.load_formula_flags_any
    monkeypatch.setattr(diff3_workers, "load_formula_flags_any", lambda *a: (gate.wait(20), real(*a))[1])
    left = _stay([("R1", 7, 100), ("R2", 4, 100), ("R3", 3, 100)])
    right = _stay([("R1", 8, 100), ("R2", 2, 100), ("R3", 3, 100)])          # R1 은 충돌
    v, *_ = _open(win, tmp_path, left, _stay(BASE), right, result=True)
    v.formula_btn.click()
    v._save()
    assert v._save_waiting == ROLE_BASE and not v.formula_btn.isEnabled()
    gate.set()
    assert _wait(lambda: ask.of("저장 완료"))
    assert v.formula_btn.isEnabled()


# ── 저장 ─────────────────────────────────────────────────────────────────────

def test_off_writes_values_as_before(win, ask, tmp_path):  # noqa: F811
    v, _l, b, _r = _open(win, tmp_path, _stay(LEFT), _stay(BASE))
    _stage(v, [(3, 1), (3, 3)])
    assert "값으로 대체: 수식 1개" in _msg(v) and "수식 포함" not in _msg(v)
    done = _save(v, ask)
    assert v._merge_worker.with_formulas is None and v._merge_worker.formulas is None
    assert "값으로 대체: 수식 1개" in done and "수식으로 저장" not in done
    assert "D3" not in _formulas(b) and _load(b)[2] == ["R2", "4", "100", "400"]


def test_on_writes_the_formula_against_the_receiving_rows(win, ask, tmp_path):  # noqa: F811
    v, _l, b, _r = _open(win, tmp_path, _stay(LEFT), _stay(BASE))
    row = next(r for r, m in enumerate(v._matrix) if m[0][2] == "R2")
    _stage(v, [(row, 1), (row, 3)])
    assert "값으로 대체: 수식 1개" in _msg(v)
    v.formula_btn.click()                          # 떠 있는 안내를 고쳐 쓴다
    assert "수식 포함: 수식 1개" in _msg(v) and "값으로 대체" not in _msg(v)
    v.formula_btn.click()
    assert "값으로 대체: 수식 1개" in _msg(v) and "수식 포함" not in _msg(v)
    v.formula_btn.click()
    done = _save(v, ask)
    assert "수식으로 저장: 셀 1개" in done and "값으로" not in done
    assert "수식 결과는 Excel에서" in done
    assert _formulas(b) == {"D2": "=B2*C2", "D3": "=B3*C3", "D4": "=B4*C4"}, "소스의 4행 수식이 받는 3행에 맞춰진다"
    assert _load(b)[2] == ["R2", "4", "100", "400"]


def test_formulas_that_cannot_move_are_listed_when_done(win, ask, tmp_path):  # noqa: F811
    left = _stay([("R1", 1, 100), ("R2", 4, 100), ("R3", 3, 100)], R2="B{0}*C{0}+MyRate-MyRate")
    v, _l, b, _r = _open(win, tmp_path, left, _stay(BASE))
    v.formula_btn.click()
    _stage(v, [(2, 1), (2, 3)])
    done = _save(v, ask)
    assert "값으로 저장된 수식: 셀 1개 (참조하는 이름이 없음 1개)\n  Data!D3" in done
    assert "D3" not in _formulas(b) and _load(b)[2][3] == "400"


@pytest.mark.parametrize("closing", [False, True])
def test_the_other_two_completion_messages_say_the_same(win, ask, tmp_path, closing):  # noqa: F811
    """탭을 닫는 중에 끝난 저장, 저장 중에 다시 열기를 누른 저장."""
    v, _l, b, _r = _open(win, tmp_path, _stay(LEFT), _stay(BASE))
    v.formula_btn.click()
    _stage(v, [(3, 1), (3, 3)])
    ask.log.clear()
    v._save(ROLE_BASE)
    if closing:
        v._closing = True
    else:
        v._start_session()
    assert _wait(lambda: ask.of("저장 완료"))
    assert "수식으로 저장: 셀 1개" in ask.of("저장 완료")[0]
    v._closing = False
    assert _wait(lambda: not v._saving_now() and not v._computing)


def test_every_direction_and_each_file_keeps_its_own_state(win, ask, tmp_path):  # noqa: F811
    v, _l, b, r = _open(win, tmp_path, _stay(LEFT), _stay(BASE))
    row = next(i for i, m in enumerate(v._matrix) if m[0][2] == "R2")
    _stage(v, [(row, 1), (row, 3)], "l>r")
    v.formula_btn.click()
    assert "수식으로 저장: 셀 1개" in _save(v, ask, ROLE_RIGHT)
    assert _formulas(r)["D3"] == "=B3*C3" and v._saved_mode == {ROLE_RIGHT: True}
    v.formula_btn.click()
    assert [v._savable(x) for x in (ROLE_LEFT, ROLE_BASE, ROLE_RIGHT)] == [False, False, True]
    v._unstage_selected()                          # 고른 칸이 없다
    _select(v.panel_b.table, [(row, 1), (row, 3)])
    v._unstage_selected()
    _stage(v, [(row, 1), (row, 3)])
    _save(v, ask)
    assert "D3" not in _formulas(b) and v._saved_mode == {ROLE_RIGHT: True, ROLE_BASE: False}
    assert _formulas(r)["D3"] == "=B3*C3", "다른 파일의 저장은 건드리지 않는다"


def test_equal_array_formulas_are_kept(win, ask, tmp_path):  # noqa: F811
    """세 파일의 배열 수식이 같으면 첫 칸만 병합해도 수식이 남는다 — 값으로 바뀐다고 말하지 않는다(2파일과 같다)."""
    import test_v240_notes as raw
    paths = [raw._book(tmp_path / name, {"Data": [
        ["ID", "N", "Dbl"], ["a", n, raw.F("B2:B3*2", n * 2, ' t="array" ref="C2:C3"')], ["b", n + 1, n * 2 + 2]]})
        for name, n in (("l.xlsx", 5), ("b.xlsx", 1), ("r.xlsx", 1))]
    v, b = win.open_merge3(*paths, ""), paths[1]
    _settled(v)
    _stage(v, [(1, 1), (1, 2)])
    assert "배열 수식의 나머지 셀 1개" in _msg(v), "꺼짐이면 값으로 바뀐다"
    v.formula_btn.click()
    assert "수식 포함: 수식 1개" in _msg(v) and "배열" not in _msg(v)
    assert "배열" not in _save(v, ask)
    assert b't="array"' in zipfile.ZipFile(b).read("xl/worksheets/sheet1.xml")


# ── 저장한 뒤의 전환 ─────────────────────────────────────────────────────────

def test_switching_after_a_save_applies_to_the_merged_cells(win, ask, tmp_path, discard_answer):  # noqa: F811
    v, _l, b, _r = _open(win, tmp_path, _stay(LEFT), _stay(BASE))
    _stage(v, [(3, 1), (3, 3)])
    _save(v, ask)
    assert not v.save_btn.isEnabled() and not v._savable(ROLE_BASE)
    v.formula_btn.click()
    assert _msg(v).startswith("다음 저장 시 병합된 셀 2개에도 적용됩니다.  | ")
    assert v.save_btn.isEnabled() and not v._staged
    v.formula_btn.click()                          # 되돌리면 저장할 것이 없다
    assert not v.save_btn.isEnabled() and "다음 저장 시" not in _msg(v)
    v._save()
    assert _msg(v) == "저장할 변경 내용이 없습니다."
    v.formula_btn.click()
    assert v.pending_cells() == v.unmerged_unsaved() == 0
    assert "수식으로 저장: 셀 1개" in _save(v, ask)
    assert _formulas(b)["D3"] == "=B3*C3" and not v.save_btn.isEnabled()
    v.formula_btn.click()
    _save(v, ask)
    assert "D3" not in _formulas(b) and _load(b)[2][3] == "400"
    v.formula_btn.click()
    v._run_refresh()                               # 전환만 남았을 때는 묻지 않는다
    _settled(v)
    assert discard_answer.calls == [] and v._saved_mode == {}


def test_ctrl_s_with_two_saved_files_does_not_speak_of_staged_cells(win, ask, tmp_path):  # noqa: F811
    v, *_ = _open(win, tmp_path, _stay(LEFT), _stay(BASE))
    for role in (ROLE_BASE, ROLE_RIGHT):
        _stage(v, [(3, 1), (3, 3)], f"l>{role}")
        _save(v, ask, role)
    v.formula_btn.click()
    v._save()
    assert _msg(v).startswith("가운데·오른쪽 파일에 저장할 내용이 있습니다.") and not v.pending_cells()


def test_a_later_save_says_that_earlier_formulas_are_affected(win, ask, tmp_path):  # noqa: F811
    v, _l, b, _r = _open(win, tmp_path, _stay([("R1", 7, 100), ("R2", 4, 100), ("R3", 3, 100)]), _stay(BASE))
    v.formula_btn.click()
    _stage(v, [(1, 3)])
    _save(v, ask)
    assert _formulas(b)["D2"] == "=B2*C2"
    v.formula_btn.click()
    assert _msg(v).startswith("다음 저장 시 병합된 셀 1개에도 적용됩니다.")
    _stage(v, [(2, 1)])
    _save(v, ask)
    assert _formulas(b) == {"D3": "=B3*C3", "D4": "=B4*C4"}


def test_the_state_follows_the_save_not_the_button(win, ask, tmp_path):  # noqa: F811
    """저장이 실패하면 마지막 저장의 상태는 그대로다."""
    v, _l, b, _r = _open(win, tmp_path, _stay(LEFT), _stay(BASE))
    _stage(v, [(3, 1), (3, 3)])
    _save(v, ask)
    v.formula_btn.click()
    os.utime(b, (1, 1))                            # 외부에서 바뀌었다
    v._save()
    assert ask.of("저장 중단") and v._saved_mode == {ROLE_BASE: False} and v._savable(ROLE_BASE)


# ── 값이 같고 수식만 다른 셀 ─────────────────────────────────────────────────

def test_cells_that_differ_only_in_the_formula_are_refused(win, ask, tmp_path):  # noqa: F811
    left = _stay([("R1", 7, 100), ("R2", 2, 100), ("R3", 3, 100)], R2="C{0}*B{0}")
    v, _l, b, _r = _open(win, tmp_path, left, _stay(BASE))
    table = v.panel_b.table

    def press():
        ask.log.clear()
        table.setFocus()
        QTest.keyClick(table, Qt.Key_Right, Qt.AltModifier)
        return ask.log
    _select(table, [(2, 3)])
    assert press() == [], "꺼져 있으면 예전처럼 반응하지 않는다"
    v._stage_selected("l>b")
    assert ask.log == [("알림", "선택한 셀 중 변경된 셀이 없습니다.")]
    v.formula_btn.click()
    assert press() == [("알림", _FORMULA_ONLY)] and not v._has_decisions()
    _select(table, [(3, 3)])                       # 같은 수식
    assert press() == []
    _select(table, [(1, 1), (1, 3), (2, 3)])
    assert press() == [] and set(v._staged) == {(1, 1), (1, 3)}
    assert "  | 값이 같고 수식만 다른 셀 1개 제외됨" in _msg(v)
    _save(v, ask)
    assert _formulas(b)["D3"] == "=B3*C3", "받는 파일의 수식이 그대로다"


def test_a_settled_conflict_brings_only_the_formula(win, ask, tmp_path):  # noqa: F811
    """한쪽이 고치고 한쪽이 지운 행에서 고친 쪽을 고르면, 값이 같은 칸의 수식도 들어간다."""
    left = _stay([("R1", 1, 100), ("R2", 1, 200), ("R3", 3, 100)], R2="C{0}*B{0}")
    v, _l, b, _r = _open(win, tmp_path, left, _stay(BASE), _stay([BASE[0], BASE[2]]), result=True)
    v.formula_btn.click()
    _stage(v, [(2, 0), (2, 1), (2, 2), (2, 3)])
    assert "수식 포함: 수식 1개" in _msg(v)
    assert "수식으로 저장: 셀 1개" in _save(v, ask)
    assert _formulas(str(tmp_path / "res.xlsx"))["D3"] == "=C3*B3"


# ── 짝이 불확실한 시트 ───────────────────────────────────────────────────────

@pytest.mark.parametrize("risk, moves", [
    ("", True), (diff3_view._RISK_ORDER, True), (diff3_view._RISK_HEADS, False), (diff3_view._RISK_TAIL, False),
    (diff3_view._RISK_COLS, False), (diff3_view._RISK_NUMBERS, False)])
def test_sheets_with_uncertain_pairs_keep_values(win, ask, tmp_path, risk, moves):  # noqa: F811
    v, _l, b, _r = _open(win, tmp_path, _stay(LEFT), _stay(BASE))
    v._auto_risk = risk
    v.formula_btn.click()
    _stage(v, [(3, 1), (3, 3)])
    assert ("수식 포함: 수식 1개" in _msg(v)) is moves and ("값으로 대체: 수식 1개" in _msg(v)) is not moves
    done = _save(v, ask)
    assert v._merge_worker.with_formulas == ({"Data": 0} if moves else {})
    assert ("D3" in _formulas(b)) is moves
    assert ("행 또는 열의 연결이 불확실한 시트 1개" in done) is not moves


def test_the_same_formula_in_an_uncertain_sheet_becomes_a_value_as_announced(win, ask, tmp_path):  # noqa: F811
    left = [["Room", None, "Rate", "Sum"], *_stay([("R1", 7, 100), *BASE[1:]])[1:]]
    v, _l, b, _r = _open(win, tmp_path, left, _stay(BASE))
    v.formula_btn.click()
    _stage(v, [(1, 1), (1, 3)])                    # 두 파일 모두 D2 = B2*C2
    assert v._formula_sheets() == {} and "값으로 대체: 수식 1개" in _msg(v)
    assert "행 또는 열의 연결이 불확실한 시트 1개" in _save(v, ask)
    assert "D2" not in _formulas(b) and _load(b)[1][3] == "700"


def test_real_header_mismatch_and_row_order(win, tmp_path):  # noqa: F811
    left = [["Room", None, "Rate", "Sum"], *_stay(BASE)[1:]]                  # 가운데 머리글이 비어 위치로 맞춘다
    v, *_ = _open(win, tmp_path, left, _stay(BASE))
    v.formula_btn.click()
    assert v._auto_risk == diff3_view._RISK_HEADS and v._formula_sheets() == {}
    v.load3(*_trio(tmp_path, _stay(BASE), _stay(BASE), _stay(BASE[:2])))
    _settled(v)
    assert v._formula_sheets() == {"Data": 0}
    v._on_key_col_changed(-1)
    _settled(v)
    assert v._auto_risk == diff3_view._RISK_ORDER and v._formula_sheets() == {"Data": -1}


# ── 여러 시트 · P4V 저장 질문 ────────────────────────────────────────────────

def _books():
    base = {"S1": _stay(BASE), "S2": _stay(BASE), "Same": _stay(BASE), "Empty": []}
    left = {**base, "S1": _stay([("R1", 7, 100), ("R2", 2, 100), ("R3", 3, 100)], R3="C{0}*B{0}"),
            "S2": [HEAD, ["R1", 1, 100, F("'S1'!D2", 700)], *_stay(BASE)[2:]],
            "Same": _stay(BASE, "PRODUCT(B{0},C{0})")}
    return left, base


def test_sheets_left_and_reopened_are_saved_together(win, ask, tmp_path):  # noqa: F811
    v, _l, b, _r = _open(win, tmp_path, *_books())
    _stage(v, [(1, 1), (1, 3)])
    _sheet(v, "S2")
    assert v._current_sheet == "S2" and v.formula_btn.isEnabled()
    _stage(v, [(1, 3)])
    v.formula_btn.click()                          # 떠나 둔 시트에도 적용된다
    _sheet(v, "S1")
    assert v._formula_sheets() == {"S1": 0, "S2": 0}
    assert "수식으로 저장: 셀 2개" in _save(v, ask)
    assert _formulas(b, "S1")["D2"] == "=B2*C2" and _formulas(b, "S2")["D2"] == "='S1'!D2"
    _sheet(v, "S2")
    v.formula_btn.click()
    assert _msg(v).startswith("다음 저장 시 병합된 셀 3개에도 적용됩니다."), "떠나 둔 시트의 병합한 칸도 센다"
    v.formula_btn.click()
    _sheet_empty(v)
    assert v.formula_btn.isEnabled() and v._formulas_on(), "빈 시트에서 저장해도 상태가 같다"
    v.formula_btn.click()
    assert v.save_btn.isEnabled()
    _save(v, ask)
    assert "D2" not in _formulas(b, "S1") and "D2" not in _formulas(b, "S2")


def _sheet_empty(v):
    v.sheet_tabs.setCurrentIndex(v._sheet_names.index("Empty"))
    assert _wait(lambda: v._compared and not v._computing)


def test_the_p4v_question_lists_formula_only_cells_when_on(win, ask, tmp_path):  # noqa: F811
    v, *_ = _open(win, tmp_path, *_books(), result=True)
    _sheet(v, "S2")
    assert v._left_out_report() == []
    v.formula_btn.click()
    assert v._left_out_report() == ["[S1] 값은 같고 수식만 다른 셀: 1개", "[Same] 값은 같고 수식이 다른 시트"]
    n = v._formula_only.pop("S1")                  # 확인이 끝나기 전에 떠났다
    assert v._left_out_report()[0] == "[S1] 값은 같고 수식만 다른 셀: 확인하지 않음"
    v._formula_only["S1"] = n
    _sheet(v, "Same")                              # 열어 보면 셀 수로 적는다
    assert v._left_out_report() == ["[S1] 값은 같고 수식만 다른 셀: 1개", "[Same] 값은 같고 수식만 다른 셀: 3개"]
    done = _save(v, ask)
    title, text = ask.log[0]
    assert title == "포함되지 않는 변경 내용" and "[Same] 값은 같고 수식만 다른 셀: 3개" in text
    assert "값으로 대체됩니다" not in text and "수식으로 저장: 셀 2개" in done
    v.formula_btn.click()
    ask.log.clear()
    _save(v, ask)
    assert [t for t, _x in ask.log] == ["저장 완료"], "꺼져 있으면 예전처럼 묻지 않는다"


def test_the_p4v_question_counts_only_formulas_that_become_values(win, ask, tmp_path):  # noqa: F811
    left = [HEAD, ["R1", 7, 100, F("B2*C2", 700)], ["R2", 2, 100, 250], ["R3", 7, 100, F("B4*C4", 300)]]
    right = _stay([*BASE[:2], ("R3", 8, 100)])                                # R3 의 숙박 일수는 충돌
    right[3][3] = F("B4*C4", 300)
    v, *_ = _open(win, tmp_path, left, _stay(BASE), right, result=True)
    assert _wait(lambda: v._formulas.get("Data"))
    assert v._formula_count(ROLE_BASE) == 2
    v.formula_btn.click()
    assert v._formula_count(ROLE_BASE) == 1, "상수를 가져오는 R2 만 값이 된다"
    assert "수식 포함: 수식 1개 · 값으로 대체: 수식 1개" in _msg(v)
    done = _save(v, ask)
    assert "수식 1개가 값으로 대체됩니다." in ask.of("포함되지 않는 변경 내용")[0]
    assert "값으로 대체: 수식 1개\n수식으로 저장: 셀 1개" in done


# ── 계산 결과가 없는 수식 ────────────────────────────────────────────────────

def _uncached(formula):
    left = _stay(BASE)
    left[2][3] = F(formula)
    return left


def test_formulas_without_results_are_not_asked_when_they_go_in(win, ask, tmp_path):  # noqa: F811
    v, _l, b, _r = _open(win, tmp_path, _uncached("B3*C3*2"), _stay(BASE))
    v.formula_btn.click()
    _stage(v, [(2, 3)])
    _save(v, ask)
    assert [t for t, _x in ask.log] == ["저장 완료"] and _formulas(b)["D3"] == "=B3*C3*2"
    v.formula_btn.click()                          # 끄면 병합한 칸이 이번에 빈 셀이 된다
    ask.log.clear()
    v._save()
    q, = ask.of()
    assert "수식 1개에 계산 결과가" in q and "Data!D3 =B3*C3*2" in q
    assert not v._saving_now() and _formulas(b)["D3"] == "=B3*C3*2"
    ask.yes = True
    _save(v, ask)
    assert _load(b)[2][3] == ""
    ask.log.clear()
    v._save()                                      # 같은 상태로는 저장할 것도, 물을 것도 없다
    assert ask.log == []


def test_formulas_without_results_that_cannot_move_are_asked(win, ask, tmp_path, monkeypatch):  # noqa: F811
    from PyQt5.QtWidgets import QMessageBox
    left = _uncached("B3*MyRate")
    left[1][1] = 9
    v, _l, b, _r = _open(win, tmp_path, left, _stay(BASE))
    before = open(b, "rb").read()
    v.formula_btn.click()
    _stage(v, [(2, 3)])
    answers = [QMessageBox.No, QMessageBox.Yes]
    asked = []
    monkeypatch.setattr(QMessageBox, "question", staticmethod(
        lambda _p, title, text, *_a, **_k: asked.append((title, text)) or answers.pop(0)))
    v._save()
    assert _wait(lambda: asked and not v._saving_now())
    title, text = asked[0]
    assert title == "저장 전 확인" and "가져올 수식 1개는" in text and "Data!D3" in text
    assert _msg(v) == "저장이 취소되었습니다. 계산 결과가 없는 수식이 포함되어 있습니다."
    assert open(b, "rb").read() == before and v._staged and v._saved_mode == {}
    v._save()
    assert _wait(lambda: not v._saving_now() and ask.of("저장 완료"))
    assert len(asked) == 2 and _load(b)[2][3] == "" and v._saved_mode == {ROLE_BASE: True}
    # 다른 칸을 더 병합해 다시 저장할 때 이미 확인한 칸을 되묻지 않는다(방법을 바꾸면 다시 확인한다)
    _stage(v, [(1, 1)])
    _save(v, ask)
    assert len(asked) == 2 and _load(b)[1][1] == "9" and _load(b)[2][3] == ""
