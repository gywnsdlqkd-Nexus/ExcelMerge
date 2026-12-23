# -*- coding: utf-8 -*-
"""merge_notes — 저장 전에 세는 것(덮이는 수식 · 빈칸 · 끝에 붙는 새 행 · 읽기 전용)."""
import os
import stat

from excelmerge import merge_notes as mn
from excelmerge.constants import DIR_A2B, DIR_B2A
from excelmerge.diff3_engine import SRC_LEFT, SRC_RIGHT


def _two(a, b, pairs):
    """pairs = [(a행 | None, b행 | None)] → (matrix, row_meta). 상태는 보지 않는다."""
    w = len(a[0])
    m = [[("x", a[i][c] if i is not None else "", b[j][c] if j is not None else "")
          for c in range(w)] for i, j in pairs]
    return m, list(pairs)


def test_effects_and_tail_rows():
    a = [["ID", "V", "W"], ["1", "10", "keep"], ["2", "x", "y"], ["9", "z", "z"]]
    b = [["ID", "V", "W"], ["1", "20", ""], ["5", "n", "n"], ["9", "z", "z"]]
    m, rm = _two(a, b, [(0, 0), (1, 1), (2, None), (None, 2), (3, 3)])
    st = {(r, c): DIR_B2A for r in (1, 2, 3) for c in range(3)}
    lay = mn.layout2(DIR_B2A)
    assert mn.merge_effects(m, rm, None, st, lay, {(1, 1), (2, 1)}) == (1, 1)   # 지울 행은 안 셈
    assert mn.merge_effects(m, rm, None, st, lay).formulas is None
    assert mn.misplaced_new_rows(rm, st, lay) == 1
    assert mn.misplaced_new_rows(rm[:-1], st, lay) == 0
    assert mn.effects_text(mn.Effects(1, 1)) == "수식 1칸이 값으로 바뀜 · 값이 있던 1칸이 빈칸이나 오류 값(#N/A 등)이 됨"
    assert mn.effects_text(mn.Effects(None, 0)) == ""


def test_source_only_column_is_ignored():
    m = [[("x", "ID", "ID"), ("x", "", "NewID")], [("x", "1", "1"), ("x", "", "5")]]
    cm = [(0, 0), (None, 1)]
    st = {(1, 1): DIR_B2A}
    assert mn.merge_effects(m, [(0, 0), (1, 1)], cm, st, mn.layout2(DIR_B2A), set()) == (0, 0)


def test_read_only(tmp_path):
    p = tmp_path / "a.xlsx"
    p.write_bytes(b"x")
    assert not mn.is_read_only(str(p))
    os.chmod(p, stat.S_IREAD)
    try:
        assert mn.is_read_only(str(p)) and "체크아웃" in mn.blocked_reason(str(p))
    finally:
        os.chmod(p, stat.S_IWRITE | stat.S_IREAD)
    assert not mn.is_read_only(str(tmp_path / "none.xlsx"))
