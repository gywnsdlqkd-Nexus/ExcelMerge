# -*- coding: utf-8 -*-
"""묶은 키를 되찾는 규칙(v241) — 기억은 그 파일 자신의 것이고, 고른 그 열임이 확실할 때만 쓴다. 합성 데이터만 쓴다."""
import json
import os
import shutil
import threading
import time

import pytest

from excelmerge import diff_view, prefs, workers
from excelmerge.constants import DIR_A2B, DIR_B2A
from test_v240_nav import _book, _wait, win  # noqa: F401  win 은 fixture
from test_v241_keys_view import (HEAD, SHOPS, _changed, _edited, _entries, _go, _key_values, _open, _parts,  # noqa: F401
                                 _paths, _refresh, _rewrite, _row_of, _save, _set, _settle, _stage, _where, boxes)

LOST = "⚠ 키 열을 찾을 수 없음: "


def _files(v):
    """키 열마다의 (A 파일 열, B 파일 열)."""
    return [tuple(v._diff_col_meta[c]) if v._diff_col_meta else (c, c) for c in v._key_cols]


def _compare(win, a, b):  # noqa: F811
    return _settle(win.open_file_compare(a, b))


def _close(win, v):  # noqa: F811
    """탭을 닫는다 — 열려 있는 두 파일을 다시 열면 새로 읽지 않고 그 탭으로 간다."""
    win._new_tab()
    win._close_tab(win.tabs.indexOf(v))


def _forget(v, side):
    prefs._update_prefs(lambda c: c["last_sheet_keys"].pop(prefs._sheet_key_id(_paths(v)[side], v._current_sheet)) and None)


def _values(v, col):
    """값만 다른 칸(머리글 행 제외) — 준비할 곳."""
    return [rc for rc in sorted(_changed(v)) if rc[1] == col and rc[0] > v._key_row
            and None not in v._diff_row_meta[rc[0]]]


# ── 기억은 그 파일 자신의 것이다 ────────────────────────────────────────────────

def _wide(edit=()):
    rows = [["Date", "Store", "Item", "Qty"], *[[f"d{i // 4}", f"s{i % 4}", f"i{i % 4}", str(i)] for i in range(12)]]
    for r in edit:
        rows[r][3] = f"new{r}"
    return rows


def test_a_key_of_another_comparison_is_not_borrowed(win, tmp_path):  # noqa: F811
    """A 에서 고른 열이 B 에 없으면, B 가 다른 비교에서 기억한 키로 넘어가지 않고 알린다. 저장해도 두 기억은 그대로다."""
    def narrow(edit):
        return [[r[0], r[2], r[3]] for r in _wide(edit)]
    a, a2 = _book(tmp_path / "a.xlsx", _wide()), _book(tmp_path / "a2.xlsx", _wide([3]))
    b, b2 = _book(tmp_path / "b.xlsx", narrow([4, 6])), _book(tmp_path / "b2.xlsx", narrow([5]))
    _set(_compare(win, a, a2), (0, 1))
    _set(_compare(win, b, b2), (0, 1))
    v = _compare(win, a, b)
    was = _entries(v)
    assert was == [[0, [0, 1], ["Date", "Store"]], [0, [0, 1], ["Date", "Item"]]]
    assert v._key_cols == (0,) and LOST + "Store(" in v.status.currentMessage()
    _stage(v, *min(rc for rc in _changed(v) if None not in v._diff_row_meta[rc[0]] and None not in v._diff_col_meta[rc[1]]), DIR_A2B)
    _save(v, "b")
    assert _entries(v) == was
    assert _compare(win, a, a2)._key_cols == (0, 1)


def test_each_file_remembers_its_own_column_numbers(win, tmp_path):  # noqa: F811
    a, b = [HEAD, *SHOPS], [["No", *HEAD], *[["x", *r] for r in _edited()]]
    v = _set(_open(win, tmp_path, a, b), (1, 2), "b")
    assert _files(v) == [(0, 1), (1, 2)]
    assert _entries(v) == [[0, [0, 1], ["Date", "Store"]], [0, [1, 2], ["Date", "Store"]]]
    back = _compare(win, *_paths(v)[::-1])
    assert _files(back) == [(1, 0), (2, 1)] and _entries(back) == _entries(v)[::-1]


def test_a_blank_header_is_found_only_at_its_own_column(win, tmp_path):  # noqa: F811
    """머리글이 빈 키 열은 자리까지 같아야 찾은 것이다 — 열이 끼어 자리가 밀리면 다른 열일 수 있어 알린다."""
    a, b = [["Date", "", "Qty"], *SHOPS], [["Date", "", "Qty"], *_edited()]
    v = _set(_open(win, tmp_path, a, b), (0, 1))
    assert _entries(v) == [[0, [0, 1], ["Date", ""]]] * 2 and _refresh(v)._key_cols == (0, 1)
    _rewrite(v, *([["No", *t[0]], *[["x", *r] for r in t[1:]]] for t in (a, b)))
    assert v._key_cols == (0,) and LOST + "B열(" in v.status.currentMessage()
    _rewrite(v, a, b)
    assert v._key_cols == (0, 1)


def test_a_blank_header_does_not_borrow_the_name_of_the_other_file(win, tmp_path):  # noqa: F811
    """한쪽 머리글만 빈 열 — 그 이름이 그 파일의 다른 열에 있어도 고른 열을 그대로 찾는다."""
    a = [["ID", "", "Name", "Val"], *[[*r, "v"] for r in SHOPS]]
    b = [["ID", "Name", "", "Val"], *[[*r, "v"] for r in _edited()]]
    v = _set(_open(win, tmp_path, a, b), (0, 1))
    want = _files(v)
    assert _files(_refresh(v)) == want
    assert _files(_compare(win, *_paths(v)[::-1])) == [t[::-1] for t in want]


def _detected():
    """저절로 찾은 머리글 화면의 짝(auto_key)이 이름 짝과 다른 두 파일 — A 의 둘째 열이 B 의 다른 이름과 짝이다."""
    rows = [[f"2026-01-{i // 4 + 1:02d}", f"S{i % 4}", f"I{i % 3}", i * 7 + 3, f"m{i}"] for i in range(12)]
    b = [[*r, f"z{i}"] for i, r in enumerate(rows[::-1])]
    b[3][4], b[7][3] = "x3", 700
    return ([["Report"], [], ["Date", "Code", "Code", "Qty", "Memo"], *rows],
            [["Report"], [], ["Date", "Store Code", "Code", "Qty", "Memo", "Note"], *b])


def test_a_key_of_the_detected_pairs_is_found_again(win, tmp_path):  # noqa: F811
    a, b = _detected()
    v = _open(win, tmp_path, a, b)
    assert v._key_row == 2 and v._raw_col_match != diff_view.match_columns(a, b, 2), "전제: 두 짝이 다르다"
    want = _files(_set(v, (0, 1)))
    assert want == [(0, 0), (1, 1)]
    for _ in range(2):
        assert _files(_refresh(v)) == want and "찾을 수 없음" not in v.status.currentMessage()
    _stage(v, *_values(v, 4)[0], DIR_B2A)
    _stage(v, *_values(v, 3)[0], DIR_A2B)
    left = {w for w in _where(v) if w[3] == DIR_A2B}
    _save(v, "a")
    assert _files(v) == want and _where(v) == left and "해제됨" not in v.status.currentMessage()
    assert _files(_compare(win, *_paths(v)[::-1])) == want


# ── 저장한 뒤에는 보던 열을 그대로 잇는다 ────────────────────────────────────────

@pytest.mark.parametrize("side", ["a", "b"])
@pytest.mark.parametrize("keys", [(1, 2), (1,)])
def test_a_header_that_moves_the_name_to_the_next_column(win, tmp_path, side, keys):  # noqa: F811
    """머리글 Code · Name 을 Name · Label 로 저장한다 — 키의 이름이 옆 열로 옮겨 가도 키는 보던 열이다."""
    rows = [[f"c{i % 5}", f"n{i // 2 if len(keys) > 1 else i}", f"k{i % 2}", str(i), f"m{i}"] for i in range(12)]
    other = [r[:] for r in rows]
    other[3][4], other[7][3] = "x3", "700"
    old = [["Code", "Name", "Kind", "Qty", "Memo"], *rows]
    new = [["Name", "Label", "Kind", "Qty", "Memo"], *other]
    v = _set(_open(win, tmp_path, *((old, new) if side == "a" else (new, old))), keys)
    want = [(c, c) for c in keys]
    assert _files(v) == want
    into, keep = (DIR_B2A, DIR_A2B) if side == "a" else (DIR_A2B, DIR_B2A)
    for c in (0, 1):
        _stage(v, 0, c, into)
    for rc in (*_values(v, 3), *_values(v, 4)):
        _stage(v, *rc, keep)
    left = {w for w in _where(v) if w[3] == keep}
    assert len(left) == 2
    _save(v, side)
    assert _files(v) == want and _where(v) == left and "해제됨" not in v.status.currentMessage()
    assert _files(_refresh(v)) == want, "기억도 새 머리글을 따라온다"
    assert _files(_compare(win, *_paths(v)[::-1])) == want


def test_saving_a_header_that_undoes_a_swap(win, tmp_path):  # noqa: F811
    v = _open(win, tmp_path, [["Start", "End", "Qty"], *SHOPS], [["End", "Start", "Qty"], *_edited()])
    v = _set(_set(v, ()), (0, 1))
    want = _files(v)
    for c in (0, 1):
        _stage(v, 0, c, DIR_B2A)
    _save(v, "a")
    assert sorted(_files(v)) == sorted(want) and sorted(_files(_refresh(v))) == sorted(want)


@pytest.mark.parametrize("keys", [(0, 1), (1,)])
def test_filling_a_blank_header_keeps_the_other_direction(win, tmp_path, keys):  # noqa: F811
    rows = SHOPS if len(keys) > 1 else [[d, f"{s}{i}", q] for i, (d, s, q) in enumerate(SHOPS)]
    a, b = [["Date", "", "Qty"], *rows], [HEAD, *_edited(rows)]
    v = _set(_open(win, tmp_path, a, b), keys)
    want = _files(v)
    assert want == [(c, c) for c in keys]
    _stage(v, 0, 1, DIR_B2A)
    for rc in _values(v, 2):
        _stage(v, *rc, DIR_A2B)
    left = {w for w in _where(v) if w[3] == DIR_A2B}
    assert len(left) == 2
    _save(v, "a")
    assert _files(v) == want and _where(v) == left and "해제됨" not in v.status.currentMessage()
    assert _files(_refresh(v)) == want


def test_saving_rewrites_only_the_memory_of_this_key(win, tmp_path):  # noqa: F811
    """저장한 머리글로 기억을 고쳐 적는 것은 이 키를 기억하던 파일뿐이다."""
    v = _set(_open(win, tmp_path, [HEAD, *SHOPS], [["Date", "Shop", "Qty"], *_edited()]), (0, 1))
    b = _paths(v)[1]
    prefs.save_sheet_keys2(b, v._current_sheet, 0, (2,), ("Qty",))      # B 는 다른 비교에서 고른 키
    v = _refresh(v)
    assert v._key_cols == (0, 1)
    _stage(v, 0, 1, DIR_B2A)
    _save(v, "a")
    assert v._key_cols == (0, 1)
    assert _entries(v) == [[0, [0, 1], ["Date", "Shop"]], [0, 2, "Qty"]]


# ── 다른 시트에서 저장하고 돌아왔을 때 ───────────────────────────────────────────

def _numbered(name="Store", back=False):
    """A 의 빈 머리글과 B 의 No 가 이름으로는 짝이 아니다 — A 에 No 를 적으면 짝이 되어 화면 열 번호가 당겨진다."""
    rows = [[f"x{i}", f"n{i % 5}", f"d{i // 4}", f"s{i % 4}", str(i), f"m{i}"] for i in range(12)]
    other = [[f"k{i}", *r[1:]] for i, r in enumerate(rows)]
    other[3][5], other[7][4] = "x3", "700"
    two = [["ID", "V"], ["1", "a"], ["2", "b"]]
    return ({"One": [["ID", "", "Date", "Store", "Qty", "Memo"], *rows], "Two": two},
            {"One": [["Key", "No", "Date", name, "Qty", "Memo"], *other], "Two": [two[0], ["1", "a"], ["2", "B"]]})


def _save_from_two(v):
    _go(v, "Two")
    v._save_staged("a")
    assert _wait(lambda: "One" in v._sheet_carry) and _settle(v)
    return _go(v, "One")


@pytest.mark.parametrize("keys", [(2, 3), (3,)])
def test_coming_back_after_saving_from_another_sheet(win, tmp_path, keys):  # noqa: F811
    v = _open(win, tmp_path, *_numbered())
    _set(v, keys)
    want = _files(v)
    assert want == [(c, c) for c in keys]
    _stage(v, 0, 1, DIR_B2A)
    _save_from_two(v)
    assert v._diff_matrix[0][v._key_cols[-1]][1] == "Store" and v._key_cols != keys, "전제: 화면 열 번호가 밀린다"
    assert _files(v) == want and "찾을 수 없음" not in v.status.currentMessage()
    assert _files(_refresh(v)) == want


def test_a_key_split_by_the_save_is_reported(win, tmp_path):  # noqa: F811
    """저장한 뒤 키 열의 짝이 갈라졌으면 A열로 조용히 바꾸지 않고 알린다."""
    v = _open(win, tmp_path, *_numbered("Shop"))
    _set(v, (2, 3))
    assert _files(v) == [(2, 2), (3, 3)]
    was = _entries(v)
    _stage(v, 0, 1, DIR_B2A)
    _save_from_two(v)
    assert v._key_cols == (0,) and LOST + "Shop(" in v.status.currentMessage() and _entries(v) == was


@pytest.mark.parametrize("keys", [(0, 2), (2,)])
def test_a_split_pair_does_not_move_the_key_of_the_saved_file(win, tmp_path, keys):  # noqa: F811
    """빈 머리글을 채워 저장하자 자리 짝이 이름 짝으로 바뀐다 — 저장한 파일의 키가 옆 열로 옮겨 가지 않고 기억도 그대로다."""
    rows = [[f"i{i}", "x", f"d{i % 3}", f"s{i // 3}", str(i)] for i in range(12)]
    a = [["ID", "", "Start", "End", "Qty"], *rows]
    b = [["ID", "Note", "End", "Start", "Qty"], *[[r[0], r[1], r[3], r[2], r[4]] for r in rows]]
    v = _set(_open(win, tmp_path, a, b), keys)
    was = _entries(v)
    assert _files(v) == [(c, c) for c in keys]
    _stage(v, 0, 1, DIR_B2A)
    v._save_staged("a")
    assert _wait(lambda: "비교 완료" in v.status.currentMessage() and v._raw_data["a"][0][1] == "Note") and _settle(v)
    assert _entries(v) == was
    if len(keys) > 1:
        assert v._key_cols == (0,) and LOST + "End(" in v.status.currentMessage()
    else:
        assert v._key_cols == keys                # 한 열은 예전 버전처럼 화면 번호 그대로다


@pytest.mark.parametrize("side", ["a", "b"])
@pytest.mark.parametrize("swap", [False, True])
def test_closing_without_coming_back_keeps_the_key(win, tmp_path, side, swap):  # noqa: F811
    """다른 시트에서 머리글까지 저장하고 돌아가지 않은 채 다시 열어도 고른 열이 키다."""
    rows = [[f"c{i % 5}", f"n{i // 2}", f"k{i % 2}", str(i)] for i in range(12)]
    two = [["ID", "V"], ["1", "a"]]
    a = {"One": [["Code", "Name", "Kind", "Qty"], *rows], "Two": two}
    b = {"One": [["Name", "Label", "Kind", "Qty"], *rows], "Two": [two[0], ["1", "b"]]}
    v = _set(_open(win, tmp_path, a, b), (1, 2))
    want = _files(v)
    assert want == [(1, 1), (2, 2)]
    for c in (0, 1):
        _stage(v, 0, c, DIR_B2A if side == "a" else DIR_A2B)
    _go(v, "Two")
    v._save_staged(side)
    assert _wait(lambda: "One" in v._sheet_carry) and _settle(v)
    names = ["Label", "Kind"] if side == "a" else ["Name", "Kind"]
    for p in _paths(v):
        assert prefs.load_sheet_keys2(p, "One") == (0, (1, 2), tuple(names))
    again = _compare(win, *(_paths(v)[::-1] if swap else _paths(v)))
    assert _files(_go(again, "One") if again._current_sheet != "One" else again) == want
    assert "찾을 수 없음" not in again.status.currentMessage()


def _two_sheets(head_a, head_b, tail=None):
    """One 에 묶은 키를 둘 표, Two 는 함께 저장할 값 하나. tail 은 B 에만 있는 끝 열의 머리글(None 이면 없음)."""
    rows = [[f"d{i // 3}", f"s{i % 3}", f"n{i}", str(i)] for i in range(9)]
    wide = [[*r, *([f"t{i}"] if tail is not None else [])] for i, r in enumerate(rows)]
    two = [["ID", "V"], ["1", "a"], ["2", "b"]]
    return ({"One": [head_a, *rows], "Two": two},
            {"One": [[*head_b, *([tail] if tail is not None else [])], *wide], "Two": [*two[:2], ["2", "B"]]})


@pytest.mark.parametrize("tail, cells", [("Note", range(10)), ("Note", [0]), ("", range(1, 10))])
@pytest.mark.parametrize("keys", [(0, 1), (0, 2)])
def test_a_new_last_column_saved_from_another_sheet(win, tmp_path, boxes, tail, cells, keys):  # noqa: F811
    """빈 머리글이 있어 자리로 맞춘 표 — 저장하는 파일에 없던 끝 열을 준비하고 다른 시트에서 저장해도 저장이 끝까지 마무리된다."""
    v = _open(win, tmp_path, *_two_sheets(["Date", "", "Store", "Qty"], ["Date", "", "Store", "Qty"], tail))
    v = _set(_go(v, "One"), keys)
    for r in cells:
        _stage(v, r, 4, DIR_B2A)
    _go(v, "Two")
    _stage(v, 2, 1, DIR_B2A)
    _save(v, "a")
    assert [t for t, _x in boxes] == ["저장 완료"] and not v._staged and not v.pending_cells()
    again = _go(_compare(win, *_paths(v)), "One") if v._current_sheet != "One" else v
    assert _files(again) == [(c, c) for c in keys] and "찾을 수 없음" not in again.status.currentMessage()


@pytest.mark.parametrize("keys, other", [((0, 1), (2, 3)), ((0,), (2,))])
def test_a_key_chosen_in_another_tab_is_not_overwritten(win, tmp_path, keys, other):  # noqa: F811
    """머리글까지 저장하는 동안의 옛 키로, 그사이 다른 탭에서 같은 시트에 새로 고른 키의 기억을 덮지 않는다."""
    a, b = _two_sheets(["Date", "Store", "Name", "Qty"], ["Day", "Shop", "Name", "Qty"])
    v = _set(_go(_open(win, tmp_path, a, b), "One"), keys)
    _stage(v, 0, 0, DIR_B2A)
    _go(v, "Two")
    _stage(v, 2, 1, DIR_B2A)
    w = _set(_go(_compare(win, _paths(v)[0], _book(tmp_path / "c.xlsx", a)), "One"), other)
    was = prefs.load_sheet_keys2(_paths(v)[0], "One")
    assert was[1] == other
    win.tabs.setCurrentIndex(win.tabs.indexOf(v))
    _save(v, "a")
    assert _files(_go(v, "One")) == [(c, c) for c in keys]        # 이 탭은 보던 키를 잇는다
    assert prefs.load_sheet_keys2(_paths(v)[0], "One") == was
    win.tabs.setCurrentIndex(win.tabs.indexOf(w))
    assert _files(_refresh(_settle(w))) == [(c, c) for c in other]


@pytest.mark.parametrize("from_two", [True, False])
def test_closing_while_saving_keeps_the_key(win, tmp_path, boxes, from_two):  # noqa: F811
    a, b = _two_sheets(["Date", "Store", "Name", "Qty"], ["Date", "Shop", "Name", "Qty"])
    v = _set(_go(_open(win, tmp_path, a, b), "One"), (0, 1))
    paths = _paths(v)
    _stage(v, 0, 1, DIR_B2A)
    if from_two:
        _go(v, "Two")
        _stage(v, 2, 1, DIR_B2A)
    v._save_staged("a")
    win._close_tab(win.tabs.indexOf(v))
    assert _wait(lambda: any(t == "저장 완료" for t, _x in boxes))
    assert prefs.load_sheet_keys2(paths[0], "One") == (0, (0, 1), ("Date", "Shop"))
    again = _go(_compare(win, *paths), "One")
    assert _files(again) == [(0, 0), (1, 1)] and "찾을 수 없음" not in again.status.currentMessage()


@pytest.mark.parametrize("from_two", [False, True])
@pytest.mark.parametrize("moved", ["inserted", "deleted"])
def test_saving_after_columns_moved_outside(win, tmp_path, boxes, moved, from_two):  # noqa: F811
    """밖에서 앞쪽 열이 끼거나 빠져 기억의 열 번호가 낡았어도, 저장이 되고 기억은 지금 열로 적힌다."""
    head = ["X", "Y", "Date", "Store", "Qty"]
    a, b = _two_sheets(["Date", "Store", "Name", "Qty"], ["Date", "Store", "Name", "Qty"])
    rows = [["x", "y", r[0], r[1], r[3]] for r in a["One"][1:]]
    a["One"], b["One"] = [head, *rows], [head, *[[*r[:4], r[4] + "0"] for r in rows]]
    v = _set(_go(_open(win, tmp_path, a, b), "One"), (2, 3))
    paths = _paths(v)
    win._new_tab()
    win._close_tab(win.tabs.indexOf(v))
    for p, sheets in zip(paths, (a, b)):
        sheets["One"] = [[f"N{i}", *r] if moved == "inserted" else r[2:] for i, r in enumerate(sheets["One"])]
        _book(p, sheets)
    at = 3 if moved == "inserted" else 0
    v = _go(_compare(win, *paths), "One")
    assert _files(v) == [(at, at), (at + 1, at + 1)]
    _stage(v, 2, at + 2, DIR_B2A)
    if from_two:
        _go(v, "Two")
        _stage(v, 2, 1, DIR_B2A)
    _save(v, "a")
    assert [t for t, _x in boxes] == ["저장 완료"] and not v.pending_cells()
    assert prefs.load_sheet_keys2(paths[0], "One") == (0, (at, at + 1), ("Date", "Store"))
    assert _files(_refresh(_go(v, "One") if from_two else v)) == [(at, at), (at + 1, at + 1)]
    assert "찾을 수 없음" not in v.status.currentMessage()


def test_an_empty_sheet_filled_from_another_sheet(win, tmp_path):  # noqa: F811
    """빈 시트에 표를 머리글째 저장하고 돌아가지 않아도, 다시 열면 고른 열이 키다."""
    a, b = _two_sheets(["Date", "Store", "Name", "Qty"], ["Date", "Store", "Name", "Qty"])
    a["One"] = []
    v = _set(_go(_open(win, tmp_path, a, b), "One"), (0, 1))
    for r in range(len(v._diff_matrix)):
        for c in range(4):
            _stage(v, r, c, DIR_B2A)
    _go(v, "Two")
    _stage(v, 2, 1, DIR_B2A)
    _save(v, "a")
    again = _go(_compare(win, *_paths(v)), "One")
    assert again._key_cols == (0, 1) and "찾을 수 없음" not in again.status.currentMessage() and not _changed(again)


@pytest.mark.parametrize("late", [0, 1.0])
def test_saving_another_sheet_while_the_key_row_changes(win, tmp_path, boxes, monkeypatch, late):  # noqa: F811
    """키 행을 바꿔 다시 비교하는 동안 다른 시트의 준비를 저장한다. late: 저장이 비교보다 먼저 끝난다."""
    a = [["ID", "Name", "Code"], ["key", "nm", "cd"], *[[f"k{i}", f"n{i}", f"c{i}"] for i in range(9)]]
    b = [["ID", "Code", "Name"], ["x1", "cd", "x2"], *[[f"k{i}", f"c{i}", f"n{i}"] for i in range(9)]]
    v = _open(win, tmp_path, {"One": a, "Two": [["ID", "V"], ["1", "a"]]}, {"One": b, "Two": [["ID", "V"], ["1", "b"]]})
    _go(v, "Two")
    _stage(v, 1, 1, DIR_B2A)
    _go(v, "One")
    _set(v, (next(c for c, t in enumerate(v._diff_col_meta) if t == (2, 1)),))
    run = workers.DiffWorker.run

    def slow(self):
        time.sleep(late)
        run(self)
    monkeypatch.setattr(workers.DiffWorker, "run", slow)
    v._on_key_row_changed(1)
    v._save_staged("a")
    assert _wait(lambda: boxes and v._shown_token == v._diff_token and "비교 완료" in v.status.currentMessage())
    assert [t for t, _x in boxes] == ["저장 완료"] and not _settle(v).pending_cells()
    assert v._key_row == 1 and _files(v) == [(2, 1)]


# ── 끝나기 전에 바꾸는 키 · 그사이 바뀐 파일 ─────────────────────────────────────────

_ABC = [["Date", "Store", "Name"], *[[f"d{i // 2}", f"s{i % 2}", f"n{i}"] for i in range(6)]]
_ABC2 = [["Shop", "Store", "Name"], *[[r[0], r[1], r[2] + "x"] for r in _ABC[1:]]]     # 머리글이 달라 위치로 견준다


def _held(monkeypatch, name, v, act, start):
    """워커(name)가 도는 동안 act 를 한다."""
    gate, cls = threading.Event(), getattr(workers, name)
    run = cls.run

    def slow(self):
        gate.wait(20)
        run(self)
    monkeypatch.setattr(cls, "run", slow)
    start()
    act()
    text = v.status.currentMessage()
    gate.set()
    return text


@pytest.mark.parametrize("keys", [(2,), (1, 2), ()])
def test_keys_do_not_change_while_saving(win, tmp_path, boxes, monkeypatch, keys):  # noqa: F811
    v = _open(win, tmp_path, _ABC, _ABC2)
    was = v._key_cols
    _stage(v, 0, 0, DIR_A2B)

    def act():
        v._on_key_cols_changed(keys, "a")
        v._on_key_row_changed(2)
    text = _held(monkeypatch, "StagedMergeWorker", v, act, lambda: v._save_staged("b"))
    assert text == "저장 중입니다. 완료된 후 다시 시도하세요."
    assert _wait(lambda: boxes) and [t for t, _x in boxes] == ["저장 완료"]
    _settle(v)
    assert (v._key_cols, v._key_row, _entries(v)) == (was, 0, [None, None])


@pytest.mark.parametrize("keys", [(2,), (1, 2)])
def test_keys_do_not_change_from_the_old_table_while_reading(win, tmp_path, monkeypatch, keys):  # noqa: F811
    v = _open(win, tmp_path, _ABC, _ABC2)
    was = v._key_cols
    text = _held(monkeypatch, "LoadWorker", v, lambda: v._on_key_cols_changed(keys, "a"), v._run_compare)
    assert text == "비교가 완료된 후 키 열을 변경하세요."
    assert _settle(v)._key_cols == was and _entries(v) == [None, None]
    v._on_key_cols_changed(keys, "a")
    assert _files(_settle(v)) == [(c, c) for c in keys]


@pytest.mark.parametrize("change", ["cols", "row"])
def test_the_screen_is_refreshed_while_asking(win, tmp_path, monkeypatch, change):  # noqa: F811
    """준비를 취소할지 묻는 동안 다시 비교가 끝나면 앞 표에서 고른 키를 적용하지 않는다."""
    v = _open(win, tmp_path, _ABC, _ABC2)
    was = v._key_cols
    _stage(v, 1, 2, DIR_A2B)

    def ask(*_):
        v._run_compare()
        _settle(v)
        return True
    monkeypatch.setattr(diff_view.confirm, "ask_discard", ask)
    v._on_key_cols_changed((1, 2), "a") if change == "cols" else v._on_key_row_changed(2)
    assert v.status.currentMessage() == "확인하는 동안 화면이 갱신되어 키를 변경하지 않았습니다. 다시 선택하세요."
    assert (_settle(v)._key_cols, v._key_row, _entries(v)) == (was, 0, [None, None])


def test_a_menu_opened_before_the_table_changed_is_ignored(win, tmp_path):  # noqa: F811
    v = _open(win, tmp_path, [HEAD, *SHOPS], [HEAD, *_edited()])
    t, got = v.panel_a.table, []
    t.key_col_changed.connect(got.append)
    was = t._key_state()
    _refresh(v)
    t._request_keys((1,), was)
    assert got == []
    t._request_keys((1,), t._key_state())
    assert got == [1]


@pytest.mark.parametrize("keys", [(0, 1), (1,)])
def test_columns_inserted_after_saving_from_another_sheet(win, tmp_path, keys):  # noqa: F811
    """다른 시트에서 함께 저장한 뒤 밖에서 열이 끼었으면, 저장 직후의 열 번호로 잇지 않는다 — 키도 남은 준비도."""
    a, b = _two_sheets(["Date", "Store", "Name", "Qty"], ["Date", "Store", "Name", "Qty"])
    a["One"][1][3], a["One"][2][2] = "77", "zz"
    v = _set(_go(_open(win, tmp_path, a, b), "One"), keys)
    _stage(v, *_values(v, 3)[0], DIR_A2B)
    _stage(v, *_values(v, 2)[0], DIR_B2A)
    _go(v, "Two")
    _stage(v, 2, 1, DIR_B2A)
    _save(v, "a")
    paths = _paths(v)
    for p, sheets in zip(paths, (a, b)):
        sheets["One"] = [[f"N{i}", *r] for i, r in enumerate(sheets["One"])]
        _book(p, sheets)
    v = _go(v, "One")
    assert _files(v) == [(c + 1, c + 1) for c in keys]
    assert not v._staged and "병합 준비 1개 해제됨" in v.status.currentMessage()
    names = ["Date", "Store"] if len(keys) > 1 else "Store"
    assert [e[2] for e in _entries(v)] == [names] * 2


def test_an_empty_file_remembers_no_nameless_key(win, tmp_path):  # noqa: F811
    """빈 시트와 비교하며 고른 묶은 키를 그 파일에 적지 않는다 — 열 수가 같은 다른 파일의 아무 열이나 키가 됐다."""
    full = [["Date", "Store", "Name", "Qty"], *[[f"d{i // 2}", f"s{i % 2}", f"n{i}", str(i)] for i in range(6)]]
    v = _set(_open(win, tmp_path, [], full), (0, 1))
    a, b = _paths(v)
    assert prefs.load_sheet_keys2(a, v._current_sheet) is None
    _close(win, v)
    c = _book(tmp_path / "c.xlsx", [["ID", "Memo", *r[:2]] if not i else [str(i), "m", *r[:2]] for i, r in enumerate(full)])
    assert _settle(_compare(win, a, c))._key_cols != (0, 1)
    _book(a, full)
    again = _settle(_compare(win, a, b))
    assert again._key_cols == (0, 1) and "찾을 수 없음" not in again.status.currentMessage()


def test_deleting_the_header_row_keeps_the_memory(win, tmp_path, boxes):  # noqa: F811
    full = [["Date", "Store", "Name", "Qty"], *[[f"d{i // 2}", f"s{i % 2}", f"n{i}", str(i)] for i in range(6)]]
    v = _set(_open(win, tmp_path, [], full), (0, 1))
    for r in range(len(v._diff_matrix)):
        for c in range(4):
            _stage(v, r, c, DIR_A2B)
    v._save_staged("b")
    assert _wait(lambda: boxes) and [t for t, _x in boxes] == ["저장 완료"]
    b = _paths(v)[1]
    assert prefs.load_sheet_keys2(b, v._current_sheet) == (0, (0, 1), ("Date", "Store"))


@pytest.mark.parametrize("side", [0, 1])
def test_differently_named_pairs_after_columns_moved(win, tmp_path, side):  # noqa: F811
    """자리로만 짝지은 열(Store / Shop)은 한 파일의 열 순서가 바뀌면 다른 열과 짝이 된다 — ⚠ 로 알린다."""
    rows = [[f"i{i % 3}", f"b{i}", f"d{i}", f"s{i}", str(i)] for i in range(9)]
    tables = [[["ID", "", "Date", name, "Qty"], *rows] for name in ("Store", "Shop")]
    v = _set(_open(win, tmp_path, *tables), (0, 3))
    paths = _paths(v)
    _close(win, v)
    _book(paths[side], [[r[0], r[1], r[3], r[2], r[4]] for r in tables[side]])
    again = _settle(_compare(win, *paths))
    assert again._key_cols != (0, 3) and "⚠ 키 열을 찾을 수 없음" in again.status.currentMessage()


def test_leaving_while_comparing_stops_the_progress_bar(win, tmp_path, monkeypatch):  # noqa: F811
    """키를 바꿔 다시 비교하는 중에 준비를 둔 시트로 돌아가도 진행 막대가 남지 않는다."""
    v = _go(_open(win, tmp_path, *_two_sheets(["Date", "Store", "Name", "Qty"], ["Date", "Store", "Name", "Qty"])), "Two")
    _stage(v, 2, 1, DIR_B2A)
    _go(v, "One")
    _held(monkeypatch, "DiffWorker", v, lambda: _go(v, "Two"), lambda: v._on_key_cols_changed((1,), "a"))
    assert len(v._staged) == 1 and v.status.progress is None


def test_two_saves_of_one_file_never_share_a_temporary_file(tmp_path):
    """두 탭이 한 파일을 함께 저장할 때 — 임시 이름이 같으면 서로의 내용이 원본이 됐다."""
    from excelmerge.file_replace import temp_beside
    names = {temp_beside(str(tmp_path / "a.xlsx"), ext) for ext in (".tmp_merge", ".em_sheets") for _ in range(20)}
    assert len(names) == 40 and all(n.endswith((".tmp_merge", ".em_sheets")) for n in names)


def test_only_one_of_two_saves_replaces_the_file(tmp_path, monkeypatch):
    """둘 다 '바뀌지 않았다' 를 확인한 뒤 차례로 덮으면, 저장했다고 알린 앞 저장이 사라진다."""
    from excelmerge import file_replace as fr
    dst = tmp_path / "a.xlsx"
    dst.write_text("old")
    os.utime(dst, (1, 1))
    expect, got, check = {str(dst): fr.file_stat(str(dst))}, {}, fr.changed_file

    def slow(e):
        out = check(e)
        time.sleep(0.2)
        return out
    monkeypatch.setattr(fr, "changed_file", slow)

    def save(name):
        src = tmp_path / f"{name}.tmp"
        src.write_text(name)
        try:
            fr.replace_file(str(src), str(dst), expect=expect)
            got[name] = True
        except fr.FileChangedError:
            got[name] = False
    ts = [threading.Thread(target=save, args=(n,)) for n in ("one", "two!")]
    [t.start() for t in ts]
    [t.join() for t in ts]
    assert sorted(got.values()) == [False, True] and got[dst.read_text()]


@pytest.mark.parametrize("first", ["a", "b"])
def test_keys_do_not_change_from_a_preview_while_the_other_file_is_read(win, tmp_path, monkeypatch, first):  # noqa: F811
    """한 파일만 연 화면에서 다른 파일을 고르고 읽는 동안 — 어느 쪽을 먼저 열었든 받지 않는다."""
    full = [["Date", "Store", "ID", "Qty"], *[[f"d{i // 2}", f"s{i % 2}", f"n{i}", str(i)] for i in range(6)]]
    paths = {"b": _book(tmp_path / "b.xlsx", full), "a": _book(tmp_path / "a.xlsx", [[r[3], r[0], r[1], r[2]] for r in full])}
    v = win.open_file_compare(*[paths[s] if s == first else "" for s in "ab"])
    t = v.panels[first].table
    assert _wait(lambda: t.model().rowCount() > 0)
    other = "ab".replace(first, "")

    def start():
        v.panels[other].path_edit.setText(str(paths[other]))
        v.panels[other]._on_path_entered()
    text = _held(monkeypatch, "LoadWorker", v, lambda: v._on_key_cols_changed((1,), first), start)
    assert text == "비교가 완료된 후 키 열을 변경하세요."
    assert _settle(v)._key_cols != (1,) and _entries(v) == [None, None]


@pytest.mark.parametrize("empty", [0, 1])
def test_a_new_key_replaces_the_one_an_empty_file_remembered(win, tmp_path, empty):  # noqa: F811
    """빈 시트 쪽에 앞서 고른 한 열이 남아, 묶은 키로 바꾼 뒤 새로고침하면 그 한 열로 돌아갔다."""
    full = [["Date", "Store", "Name", "Qty"], *[[f"d{i // 2}", f"s{i % 2}", f"n{i}", str(i)] for i in range(6)]]
    v = _set(_open(win, tmp_path, *([], full)[::1 - 2 * empty]), (1,))
    assert None not in _entries(v)
    v = _set(v, (0, 1))
    assert _entries(v)[empty] is None and _refresh(v)._key_cols == (0, 1)
    _close(win, v)
    assert _settle(_compare(win, *_paths(v)[::-1]))._key_cols == (0, 1)


@pytest.mark.parametrize("empty", [0, 1])
def test_a_file_emptied_outside_keeps_the_key_of_the_other(win, tmp_path, empty):  # noqa: F811
    v = _set(_open(win, tmp_path, [HEAD, *SHOPS], [HEAD, *_edited()]), (0, 1))
    paths = _paths(v)
    _close(win, v)
    _book(paths[empty], [])
    again = _settle(_compare(win, *paths))
    assert again._key_cols == (0, 1) and "찾을 수 없음" not in again.status.currentMessage()


def test_a_warning_after_saving_stays_after_a_refresh(win, tmp_path, boxes):  # noqa: F811
    """저장으로 머리글의 짝이 자리 기준으로 바뀌면 두 키 열이 갈라진다 — 새로고침해도 다른 열을 키로 쓰지 않는다."""
    rows = [[f"d{i // 2}", f"s{i}", f"l{i}", f"e{i}"] for i in range(8)]
    a = [["Date", "Store", "Lang", "Desc"], *rows]
    b = [["Report"], ["Store", "Date", "Lang", "Desc"], *[[r[1], r[0], *r[2:]] for r in rows]]
    v = _set(_open(win, tmp_path, a, b), (0, 1))
    assert _files(v) == [(0, 1), (1, 0)]
    _stage(v, 0, next(c for c, t in enumerate(v._diff_col_meta) if t[0] == 2), DIR_B2A)
    v._save_staged("a")
    assert _wait(lambda: boxes) and LOST in _settle(v).status.currentMessage()
    assert LOST in _refresh(v).status.currentMessage() and v._key_cols == (0,)


def test_what_was_dropped_stays_dropped(win, tmp_path, monkeypatch):  # noqa: F811
    """밖에서 바뀌어 이어 가지 않기로 한 시트를 비교 도중 떠났다가, 파일이 되돌려진 뒤 돌아와도 멈추지 않는다."""
    a, b = _two_sheets(["Date", "Store", "Name", "Qty"], ["Date", "Store", "Name", "Qty"])
    a["One"][1][3], a["One"][2][2] = "77", "zz"
    v = _set(_go(_open(win, tmp_path, a, b), "One"), (0, 1))
    _stage(v, *_values(v, 3)[0], DIR_A2B)
    _stage(v, *_values(v, 2)[0], DIR_B2A)
    _go(v, "Two")
    _stage(v, 2, 1, DIR_B2A)
    _save(v, "a")
    path = _paths(v)[1]
    shutil.copy2(path, tmp_path / "keep")
    _book(path, {**b, "One": [[*r, "x"] for r in b["One"]]})

    def leave():
        assert _wait(lambda: v._raw_data["a"])
        v.sheet_tabs.setCurrentIndex(v._sheet_names.index("Two"))
    _held(monkeypatch, "DiffWorker", v, leave, lambda: v.sheet_tabs.setCurrentIndex(v._sheet_names.index("One")))
    _settle(v)
    shutil.copy2(tmp_path / "keep", path)
    v = _go(v, "One")
    assert v._key_cols == (0, 1) and not v._staged and v.status.progress is None


@pytest.mark.parametrize("names", [("Shop", "Lang"), ("Laden", "Sprache")])
@pytest.mark.parametrize("saved", ["a", "b", None])
def test_a_file_saved_in_another_comparison_keeps_its_key(win, tmp_path, boxes, names, saved):  # noqa: F811
    """머리글이 다른 자리 짝 — 열 순서가 다른 셋째 파일과 비교하고 돌아와도 원래 비교의 키를 잃지 않는다."""
    vals = [[f"i{i}", f"s{i % 2}", f"l{i // 2}", f"q{i}"] for i in range(8)]
    a = _book(tmp_path / "a.xlsx", [["ID", "Store", "Lang", "Qty"], *vals])
    b = _book(tmp_path / "b.xlsx", [["ID", *names, "Qty"], *vals])
    c = _book(tmp_path / "c.xlsx", [[names[1], "ID", names[0], "Qty"], *[[r[2], r[0], r[1], r[3] + "c"] for r in vals]])
    v = _set(_compare(win, a, b), (1, 2))
    assert _files(v) == [(1, 1), (2, 2)]
    _close(win, v)
    v = _compare(win, c, b)
    keys = sorted(_files(v))
    assert keys == [(0, 2), (2, 1)]
    if saved:
        _stage(v, 1, next(k for k, t in enumerate(v._diff_col_meta) if t == (3, 3)), DIR_B2A if saved == "a" else DIR_A2B)
        _save(v, saved)
    else:
        key = v._key_cols
        v = _set(_set(v, (key[0],)), key)
    assert sorted(_files(_refresh(v))) == keys
    _close(win, v)
    v = _compare(win, a, b)
    if saved or names[1] == "Lang":      # 한 열로 바꿨다가 다시 고르면 순서가 남지 않아, 이름으로 이어지는 짝만 되찾는다
        assert _files(v) == [(1, 1), (2, 2)] and LOST not in v.status.currentMessage()


@pytest.mark.parametrize("saved", ["a", "b"])
def test_a_save_keeps_the_order_each_file_remembered(win, tmp_path, boxes, saved):  # noqa: F811
    """셋째 파일도 다른 비교에서 고른 키를 기억하고 있을 때 — 저장이 한 파일의 순서를 다른 파일에 옮겨 적지 않는다."""
    vals = [[f"i{i}", f"s{i % 2}", f"l{i // 2}", f"q{i}"] for i in range(8)]
    turned = [["Sprache", "ID", "Laden", "Qty"], *[[r[2], r[0], r[1], r[3] + "c"] for r in vals]]
    a = _book(tmp_path / "a.xlsx", [["ID", "Store", "Lang", "Qty"], *vals])
    b = _book(tmp_path / "b.xlsx", [["ID", "Laden", "Sprache", "Qty"], *vals])
    c, d = [_book(tmp_path / f"{n}.xlsx", turned) for n in "cd"]
    _close(win, _set(_compare(win, c, d), (0, 2)))
    _close(win, _set(_compare(win, a, b), (1, 2)))
    v = _compare(win, c, b)
    _stage(v, 1, next(k for k, t in enumerate(v._diff_col_meta) if t == (3, 3)), DIR_B2A if saved == "a" else DIR_A2B)
    _save(v, saved)
    _close(win, v)
    for pair, want in (((a, b), [(1, 1), (2, 2)]), ((c, d), [(0, 0), (2, 2)]), ((c, b), [(0, 2), (2, 1)])):
        v = _compare(win, *pair)
        assert sorted(_files(v)) == want and LOST not in v.status.currentMessage()
        _close(win, v)


@pytest.mark.parametrize("turned", [False, True])
@pytest.mark.parametrize("names", [("Laden", ""), ("", "")])
@pytest.mark.parametrize("change", ["added", "removed"])
def test_a_shifted_file_without_common_names_is_reported(win, tmp_path, names, change, turned):  # noqa: F811
    """같은 이름이 하나도 없고 키 머리글이 빈 표 — 열이 끼거나 빠지면 자리만 맞는 옆 열을 키로 쓰지 않는다."""
    vals = [[f"i{i}", f"s{i % 2}", f"l{i // 2}", f"q{i}"] for i in range(8)]
    a = _book(tmp_path / "a.xlsx", [["ID", "Store", "Lang", "Qty"], *vals])
    b = _book(tmp_path / "b.xlsx", [["Nr", *names, "Menge"], *vals])
    v = _set(_compare(win, a, b), (1, 2))
    _close(win, v)
    pair = (b, a) if turned else (a, b)
    v = _compare(win, *pair)
    assert v._key_cols == (1, 2) and LOST not in v.status.currentMessage()
    _close(win, v)
    rows = [["Nr", *names, "Menge"], *vals]
    _book(tmp_path / "b.xlsx", [["Neu", *r] for r in rows] if change == "added" else [r[1:] for r in rows])
    assert LOST in _compare(win, *pair).status.currentMessage()


def test_names_of_one_file_are_one_lock(tmp_path):
    """표기만 다른 경로로 연 두 탭이 함께 저장해도 하나씩 바꾼다."""
    from excelmerge.file_replace import _same_file_key as key
    d = tmp_path / "long folder name"
    d.mkdir()
    f = d / "Target File.xlsx"
    f.write_text("x")
    same = [str(f), str(d / ".." / d.name / f.name)]
    if os.name == "nt":
        import _winapi
        import ctypes
        _winapi.CreateJunction(str(d), str(tmp_path / "junction"))
        short = ctypes.create_unicode_buffer(600)
        ctypes.windll.kernel32.GetShortPathNameW(str(f), short, 600)
        same += [str(f).upper(), str(f).replace("\\", "/"), str(tmp_path / "junction" / f.name), short.value,
                 "\\\\?\\" + str(f), "\\\\?\\" + short.value]
    assert len({key(p) for p in same}) == 1
    assert key(str(d / "other.xlsx")) != key(str(f))


# ── 두 파일에서 함께 고른 키 ─────────────────────────────────────────────────────

def test_a_new_column_of_the_same_name_in_b(win, tmp_path):  # noqa: F811
    """B 의 키 열 앞에 같은 이름의 열이 끼어들면 고르지 않은 열이 키가 되지 않는다 — 여는 순서와 상관없이 알린다."""
    b = [["Date", "Store", "Store", "Qty"], *[[r[0], f"old{i}", *r[1:]] for i, r in enumerate(_edited())]]
    v = _set(_open(win, tmp_path, [HEAD, *SHOPS], [HEAD, *_edited()]), (0, 1))
    v = _rewrite(v, [HEAD, *SHOPS], b)
    assert v._key_cols == (0,) and LOST in v.status.currentMessage()
    back = _compare(win, *_paths(v)[::-1])
    assert back._key_cols == (0,) and LOST in back.status.currentMessage()
    assert _rewrite(v, [HEAD, *SHOPS], [HEAD, *_edited()])._key_cols == (0, 1)


def test_columns_reordered_beside_a_blank_header(win, tmp_path):  # noqa: F811
    """빈 머리글이 있어 자리끼리 맞춘 표에서 B 의 열 순서가 바뀌면, 이름이 다른 두 열을 키로 묶지 않는다."""
    rows = [[f"i{i % 3}", "x", f"d{i}", f"s{i // 2}", str(i)] for i in range(12)]
    a = [["ID", "", "Date", "Store", "Qty"], *rows]
    v = _set(_open(win, tmp_path, a, [r[:] for r in a]), (0, 2))
    v = _rewrite(v, a, [[r[0], r[1], r[3], r[2], r[4]] for r in a])
    assert v._key_cols == (0,) and LOST in v.status.currentMessage()


def test_refresh_does_not_cross_the_key_columns(win, tmp_path):  # noqa: F811
    """저절로 찾은 머리글 화면 — 키 열의 이름이 두 파일에서 돌아가 있어도 F5 뒤에 서로의 짝이 엇갈리지 않는다."""
    rows = [[f"v{i % 3}", f"l{i // 3}", f"q{i}", str(i)] for i in range(12)]
    a = [["Report"], [], ["Val", "Lang", "Qty", "ID"], *rows]
    b = [["Report"], [], ["Qty", "Val", "Lang", "Qty", ""], *[[*r, str(i)] for i, r in enumerate(rows)]]
    v = _set(_open(win, tmp_path, a, b), (0, 1, 2))
    want, was = _files(v), _changed(v)
    assert want == [(0, 0), (1, 1), (2, 2)]
    assert _files(_refresh(v)) == want and _changed(v) == was


def test_json_values_outside_the_table_stay_in_the_key(win, tmp_path):  # noqa: F811
    def book(name, ver, qty):
        p = tmp_path / name
        p.write_text(json.dumps({"ver": ver, "rows": [
            {"Date": f"d{i // 3}", "Store": f"s{i % 3}", "Qty": qty if i == 4 else i} for i in range(9)]}), encoding="utf-8")
        return str(p)
    v = _compare(win, book("a.json", "1", 4), book("b.json", "2", 77))
    last = len(v._diff_matrix[0]) - 1
    assert v._raw_data["a"].extra_rows and last == 3
    _set(v, (0, 1, last))
    assert v._key_cols == (0, 1, last)
    assert _refresh(v)._key_cols == (0, 1, last) and "찾을 수 없음" not in v.status.currentMessage()


# ── 실제로 있는 열만 키가 된다 ───────────────────────────────────────────────────

PLAIN = [["Date", "Store", "Lang", "Val"], *[[f"d{i // 3}", f"s{i % 3}", f"e{i % 2}", f"v{i}"] for i in range(9)]]


@pytest.mark.parametrize("cleared", [False, True])
@pytest.mark.parametrize("keys", [(1,), (3,), (1, 2)])
@pytest.mark.parametrize("side", ["a", "b"])
def test_a_title_line_in_one_file_only(win, tmp_path, boxes, cleared, keys, side):  # noqa: F811
    """한 파일에만 제목 줄이 있으면 이름 짝이 파일에 없는 열을 가리킨다 — 키는 두 파일에 실제로 있는 열이다."""
    other = [r[:] for r in PLAIN]
    other[3][3] = "new"
    pair = [["Umsatz"], *PLAIN], other
    v = _open(win, tmp_path, *(pair if side == "a" else pair[::-1]))
    if cleared:
        _set(v, ())
    _set(v, keys)
    assert _files(v) == [(c, c) for c in keys] and not boxes
    both = [r for r, t in enumerate(v._diff_row_meta) if None not in t]
    assert len(both) >= 9, "제목 줄을 뺀 행은 모두 맞춰진다"
    assert _files(_refresh(v)) == [(c, c) for c in keys]


def test_a_column_beyond_a_file_is_not_joined_to_the_key(win, tmp_path, boxes):  # noqa: F811
    """이름 짝에만 있고 파일에는 없는 열은 묶은 키가 되지 않는다."""
    a = [["Id", "Lang", "Text", "", ""], *[[str(i // 2), "ko" if i % 2 else "en", f"t{i}", "p", "q"] for i in range(8)]]
    b = [["Id", "Lang", "Text"], *[r[:3] for r in a[1:]]]
    b[4][2] = "new"
    v = _open(win, tmp_path, a, b)
    beyond = [c for c, (x, y) in enumerate(v._diff_col_meta or [(c, c) for c in range(5)]) if x is not None and x > 2]
    assert beyond
    was = v._key_cols, _entries(v)
    v._on_key_cols_changed((0, beyond[0]))
    assert len(boxes) == 1 and "한쪽 파일에만 있어" in boxes[0][1]
    assert (_settle(v)._key_cols, _entries(v)) == was


# ── 파일이 하나뿐일 때 ───────────────────────────────────────────────────────────

def test_the_key_row_of_a_grouped_key_needs_two_files(win, tmp_path):  # noqa: F811
    a, b = [HEAD, ["date", "text", "int"], *SHOPS], [HEAD, ["date", "text", "int"], *_edited()]
    v = _set(_open(win, tmp_path, a, b), (0, 1))
    was, path_b = _entries(v), _paths(v)[1]
    v.panel_b.path_edit.setText("")
    v._run_refresh()
    assert _wait(lambda: v._preview_data["a"] and v.panel_a.table._model._mode == "preview")
    v._on_key_row_changed(1)
    assert v._key_row == 0 and "두 파일을 비교할 때 키 행을 변경할 수 있습니다." in v.status.currentMessage()
    v.panel_b.path_edit.setText(path_b)
    assert _entries(v) == was
    assert _refresh(v)._key_cols == (0, 1) and v._key_row == 0
