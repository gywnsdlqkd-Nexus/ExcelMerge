# -*- coding: utf-8 -*-
"""여러 열을 묶은 키의 화면(v241) — 머리글 메뉴 · 표시 · 기억 · 준비 · 저장한 뒤 이어 가기 · 상태바. 합성 데이터만 쓴다."""
import json
import re

import pytest
from PyQt5.QtCore import QItemSelection, QItemSelectionModel, QPoint, Qt
from PyQt5.QtWidgets import QMenu, QMessageBox

from excelmerge import diff_model, diff_view, prefs, widgets
from excelmerge.constants import DIR_A2B, DIR_B2A, STATUS_SAME
from excelmerge.theme import HEADER_KEY_BG
from test_v240_nav import _book, _open3, _wait, win  # noqa: F401  win 은 fixture

HEAD = ["Date", "Store", "Qty"]
SHOPS = [[d, s, f"{d}{s}"] for d in ("d1", "d2", "d3") for s in "NSW"]
CLEAR = "🔓  키 열 해제 (행 순서로 비교)"


def _edited(rows=SHOPS):
    """역순으로 두고 값 두 개를 고친 표 — Date 만으로는 키가 겹친다."""
    out = [r[:] for r in rows[::-1]]
    out[0][2], out[4][2] = "new0", "new4"
    return out


def _ready(v):
    return (v._diff_matrix and v._shown_token == v._diff_token and v._post_save_carry is None
            and not getattr(v, "_save_in_flight", False) and not getattr(v, "_saving_jobs", []))


def _settle(v):
    assert _wait(lambda: _ready(v)), v.status.currentMessage()
    return v


def _open(win, tmp_path, a, b, name=""):  # noqa: F811
    return _settle(win.open_file_compare(_book(tmp_path / f"{name}a.xlsx", a), _book(tmp_path / f"{name}b.xlsx", b)))


def _shops(win, tmp_path, keys=(0, 1), name=""):  # noqa: F811
    v = _open(win, tmp_path, [HEAD, *SHOPS], [HEAD, *_edited()], name)
    return _set(v, keys) if keys else v


def _set(v, cols, side="a"):
    v._on_key_cols_changed(cols, side)
    return _settle(v)


def _refresh(v):
    v.status.showMessage("")
    v._run_refresh()
    return _settle(v)


def _parts(v):
    return v.status.currentMessage().split("  | ")


def _changed(v):
    return {(r, c) for r, row in enumerate(v._diff_matrix) for c, cell in enumerate(row) if cell[0] != STATUS_SAME}


def _tables(v):
    return [p.table for p in v.panels.values()]


def _shown_keys(v):
    return [(t._key_row, t._key_cols, t._model._key_cols) for t in _tables(v)]


def _paths(v):
    return [v.panel_a.get_path(), v.panel_b.get_path()]


def _entries(v, sheet=None):
    """두 파일의 시트별 키 기억(저장된 모양 그대로)."""
    m = prefs._read_prefs().get("last_sheet_keys", {})
    return [m.get(prefs._sheet_key_id(p, sheet or v._current_sheet)) for p in _paths(v)]


def _row_of(v, *vals):
    """앞쪽 열의 A 값(없으면 B 값)이 vals 인 화면 행."""
    hits = [r for r, row in enumerate(v._diff_matrix) if tuple(c[1] or c[2] for c in row[:len(vals)]) == vals]
    assert len(hits) == 1, (vals, hits)
    return hits[0]


def _stage(v, r, c, d):
    v.panels["a"].table.clearSelection()
    t = v.panel_a.table
    t.setCurrentIndex(t.model().index(r, c))
    v._stage_selected(d)
    assert v._staged.get((r, c)) == d


@pytest.fixture
def boxes(win, monkeypatch):  # noqa: F811
    seen = []
    monkeypatch.setattr(QMessageBox, "information", staticmethod(lambda _p, title, text, *a: seen.append((title, text))))
    return seen


class _Head:
    """누른 열을 정해 주는 머리글 — 화면 좌표를 재지 않는다."""
    def __init__(self, col):
        self.col = col

    def logicalIndexAt(self, _pos):
        return self.col

    def mapToGlobal(self, pos):
        return pos


@pytest.fixture
def menu(monkeypatch):
    """menu(view, side, col, where, pick) → 항목 글자들. pick 으로 시작하는 항목이 있으면 고른다."""
    want, seen = [None], []

    def shown(m, *_a):
        acts = [x for x in m.actions() if x.text()]
        seen.append([x.text() for x in acts])
        return next((x for x in acts if want[0] and x.text().startswith(want[0])), None)

    def popup(m, *_a):
        act = shown(m)
        if act is not None:
            act.trigger()
    monkeypatch.setattr(QMenu, "exec_", shown)
    monkeypatch.setattr(QMenu, "popup", popup)

    def run(view, side, col, where="body", pick=None):
        want[0] = pick
        table = view.panels[side].table
        if where == "body":
            table._show_header_context_menu(QPoint(0, 0), _Head(col))
        else:
            fc = view._freeze[side]
            with monkeypatch.context() as m:
                m.setattr(fc.corner, "horizontalHeader", lambda: _Head(col))
                fc._corner_col_menu(QPoint(0, 0))
        return seen[-1]
    return run


def _keys(texts):
    return [x for x in texts if "키 열" in x]


# ── 1 · 2. 메뉴와 신호 ────────────────────────────────────────────────────────

SET, ADD, DROP = "키 열로 설정  [{}열]", "키 열에 추가  [{}열]", "키 열에서 제거  [{}열]"


@pytest.mark.parametrize("now, picked, on, want", [
    ((), [], 0, [SET.format("A")]),
    ((), [0, 1], 1, [SET.format("A, B")]),
    ((), [1, 2], 1, [SET.format("B, C")]),
    ((0,), [], 0, [CLEAR]),
    ((0,), [], 1, [SET.format("B"), ADD.format("B")]),
    ((0,), [0, 1], 0, [SET.format("A, B"), CLEAR]),
    ((0,), [1, 2], 2, [SET.format("B, C"), ADD.format("B, C")]),
    ((0, 1), [], 1, [DROP.format("B"), CLEAR]),
    ((0, 1), [], 2, [SET.format("C"), ADD.format("C")]),
    ((0, 1), [0, 1], 0, [CLEAR]),
    ((0, 1), [1, 2], 1, [SET.format("B, C"), ADD.format("C"), CLEAR]),
    ((0, 1), [1, 2], 0, [DROP.format("A"), CLEAR]),                   # 선택 밖의 열을 누르면 그 열 하나
])
def test_key_items_follow_the_header_selection(win, tmp_path, menu, now, picked, on, want):  # noqa: F811
    v = _shops(win, tmp_path, None)
    _set(v, now)
    for side in "ab":
        t = v.panels[side].table
        t._select_cols(picked) if picked else t.clearSelection()
        assert _keys(menu(v, side, on)) == want
        assert _keys(menu(v, side, on, "band")) == want


def test_a_cell_range_or_blank_filler_columns_do_not_widen_the_key(win, tmp_path, menu):  # noqa: F811
    v = _shops(win, tmp_path, None)
    t = v.panel_a.table
    m = t.model()
    t.selectionModel().select(QItemSelection(m.index(2, 1), m.index(4, 2)), QItemSelectionModel.ClearAndSelect)
    for where in ("body", "band"):
        assert _keys(menu(v, "a", 2, where)) == [SET.format("C"), ADD.format("C")]
    t._select_cols(range(m.columnCount()))                  # Ctrl+A — 데이터 오른쪽의 빈 열까지 선택된다
    assert _keys(menu(v, "a", 1)) == [SET.format("A, B, C"), CLEAR]
    t.clearSelection()
    assert _keys(menu(v, "a", 4)) == [SET.format("E")]


@pytest.mark.parametrize("where", ["body", "band"])
def test_one_pick_sends_one_signal(win, tmp_path, menu, where):  # noqa: F811
    v = _shops(win, tmp_path, None)
    t, got = v.panel_a.table, []
    t.key_col_changed.connect(lambda c: got.append(("one", c)))
    t.key_cols_changed.connect(lambda cs: got.append(("many", cs)))
    for on, pick, sent, keys in ((1, "키 열에 추가", ("many", (0, 1)), (0, 1)), (0, "키 열에서 제거", ("one", 1), (1,)),
                                 (2, "키 열로 설정", ("one", 2), (2,)), (2, "🔓", ("one", -1), ())):
        got.clear()
        menu(v, "a", on, where, pick)
        assert got == [sent]
        assert _settle(v)._key_cols == keys
        assert _shown_keys(v) == [(0, keys, keys)] * 2


def test_a_menu_made_for_an_older_key_is_ignored(win, tmp_path):  # noqa: F811
    v = _shops(win, tmp_path)
    t, got = v.panel_a.table, []
    t.key_cols_changed.connect(got.append)
    t.key_col_changed.connect(got.append)
    t._request_keys((0, 2), ((0,), t._filled))                            # 띠 메뉴가 떠 있는 사이 키가 A → A, B 로 바뀌었다
    t._request_keys((), ((0,), t._filled))
    assert got == [] and v._key_cols == (0, 1)


def test_three_file_and_preview_menus_stay_as_they_were(win, tmp_path, menu):  # noqa: F811
    v3 = _open3(win, tmp_path, [HEAD, *SHOPS], [HEAD, *_edited()], [HEAD, *SHOPS])
    side, t = next(iter(v3.panels.items()))
    got = []
    t.table.key_col_changed.connect(got.append)
    t.table.key_cols_changed.connect(lambda _c: pytest.fail("3파일은 키가 한 열이다"))
    assert _keys(menu(v3, side, 1)) == [SET.format("B")] == _keys(menu(v3, side, 1, "band"))
    assert _keys(menu(v3, side, 0)) == [CLEAR]
    t.table._select_cols([0, 1])
    assert _keys(menu(v3, side, 1)) == []
    t.table.clearSelection()
    menu(v3, side, 1, pick="키 열로 설정")
    assert got == [1]

    v = win.open_file_compare(_book(tmp_path / "one.xlsx", [HEAD, *SHOPS]), "")
    assert _wait(lambda: v._preview_data["a"])
    assert _keys(menu(v, "a", 1)) == [SET.format("B")]
    v.panel_a.table._select_cols([0, 1])
    assert _keys(menu(v, "a", 1)) == []


def test_the_key_can_be_changed_when_one_file_is_left(win, tmp_path, menu):  # noqa: F811
    v = _shops(win, tmp_path)
    v.panel_b.path_edit.setText("")
    v._run_refresh()
    assert _wait(lambda: v._preview_data["a"] and v.panel_a.table._model._mode == "preview")
    v._on_key_cols_changed((0, 1, 2))
    assert v._key_cols == (0, 1), "묶은 키는 두 파일을 비교할 때만 고른다"
    menu(v, "a", 2, pick="키 열로 설정")
    assert v._key_cols == (2,) and [t._key_cols for t in _tables(v)] == [(2,)] * 2


def test_a_key_outside_the_table_is_not_joined(win, tmp_path, menu):  # noqa: F811
    """이름이 하나도 맞지 않는 행을 키 행으로 고르면 한 열 키는 화면 밖 번호로 남는다(v240 과 같다)."""
    a = [["Code", "Lang", "Text", "Ver"], *[[f"c{i}", x, f"t{i}{x}", f"v{i}"] for i in range(4) for x in ("ko", "en")]]
    v = _open(win, tmp_path, a, [["Lang", "New", "Code", "Text"], *[[r[1], "z", r[0], r[2]] for r in a[:0:-1]]])
    v._on_key_row_changed(1)
    _settle(v)
    assert v._key_cols[0] >= len(v._diff_matrix[0]), "전제: 키가 화면 밖이다"
    for where in ("body", "band"):
        assert _keys(menu(v, "a", 2, where)) == [SET.format("C")]


# ── 3. 열 문자 ────────────────────────────────────────────────────────────────

LANGS = [["Id", "Code", "Lang", "Text"], *[[str(i), f"c{i}", lang, f"t{i}{lang}"] for i in range(1, 5) for lang in ("ko", "en")]]


def _shifted(rows=LANGS, head="Tenant"):
    """맨 앞에 열이 끼고 순서가 뒤집힌 표."""
    return [[head, *rows[0]], *[["x", *r] for r in rows[:0:-1]]]


def _langs(win, tmp_path, name="", rows=LANGS):  # noqa: F811
    """Id · Lang 을 묶은 화면. 처음에는 A 에 없는 Tenant 가 첫 열이라 위치로 견주므로 A 표의 열로 고른다."""
    v = _set(_open(win, tmp_path, rows, _shifted(), name), (0, 2))
    assert v._key_cols == (1, 3) and v._diff_col_meta[0] == (None, 0)
    return v


def test_menu_letters_match_the_header_of_each_table(win, tmp_path, menu):  # noqa: F811
    v = _langs(win, tmp_path)
    for side, letters in (("a", "ABCD"), ("b", "BCDE")):
        t = v.panels[side].table
        shown = [t.model().headerData(c, Qt.Horizontal) for c in range(1, 5)]
        assert shown == list(letters)
        for c, letter in zip(range(1, 5), letters):
            texts = menu(v, side, c)
            assert all(f"[{letter}열]" in x for x in texts if "[" in x) and texts
        # 그 파일에 없는 열은 다른 파일의 문자 — A 표의 머리글은 '-' 다
        texts = menu(v, side, 0)
        assert any(x.startswith("비교에서 제외  [A열]") for x in texts) and any("병합 준비  [A열]" in x for x in texts)
        t._select_cols([2, 4])
        assert f"비교에서 제외  [{letters[1]}, {letters[3]}열]" in menu(v, side, 2)
        assert ADD.format(f"{letters[1]}, {letters[3]}") in menu(v, side, 4, "band")
        t.clearSelection()


# ── 4. 표시와 제외 ────────────────────────────────────────────────────────────

def _painted(v):
    out = []
    for t in _tables(v):
        m = t.model()
        cols = range(len(v._diff_matrix[0]))
        marks = [{c for c in cols if m.headerData(c, Qt.Horizontal, Qt.DecorationRole) is not None
                  and m.headerData(c, Qt.Horizontal, Qt.BackgroundRole) == HEADER_KEY_BG
                  and m.headerData(c, Qt.Horizontal, Qt.FontRole).bold()},
                 {c for c in cols if m.headerData(c, Qt.Horizontal, Qt.BackgroundRole) == HEADER_KEY_BG
                  or m.headerData(c, Qt.Horizontal, Qt.FontRole).bold()}]
        assert marks[0] == marks[1]
        out.append(marks[0])
    return out


def test_every_key_column_is_marked_and_repainted(win, tmp_path):  # noqa: F811
    v = _shops(win, tmp_path)
    assert _painted(v) == [{0, 1}] * 2
    told = []
    v.panel_a.table.model().headerDataChanged.connect(
        lambda o, a, b: told.extend(range(a, b + 1)) if o == Qt.Horizontal else None)
    v._on_key_cols_changed((1, 2), "a")
    assert set(told) >= {0, 1, 2}, "뺀 열도 다시 그려야 표시가 바로 사라진다"
    assert _painted(v) == [{1, 2}] * 2
    _settle(v)


def test_no_key_column_can_be_excluded(win, tmp_path, menu):  # noqa: F811
    v = _shops(win, tmp_path)
    t = v.panel_a.table
    t._select_cols([0, 1, 2])
    for where in ("body", "band"):
        assert [x for x in menu(v, "a", 1, where) if "제외" in x] == ["비교에서 제외  [C열]"]
    v._on_columns_exclude_set([0, 1, 2], True)
    assert v._excluded_cols == {2}
    for p in _paths(v):                                      # 예전 키일 때 제외해 둔 열
        prefs.save_sheet_excluded2(p, v._current_sheet, [["Store", 0], ["Qty", 0]])
    assert _refresh(v)._excluded_cols == {2}
    v._post_save_carry = {"keep": 0, "excluded": {(0, 0), (1, 1), (2, 2)}, "merged": set(), "staged": [], "lost": 0}
    v._apply_post_save_carry()
    assert v._excluded_cols == {2}


# ── 6. 한쪽 파일에만 있는 열 ───────────────────────────────────────────────────

def test_a_one_sided_column_is_refused_as_a_whole(win, tmp_path, boxes, discard_answer):  # noqa: F811
    v = _langs(win, tmp_path, rows=[*LANGS[:-1], ["4", "c4", "en", "edited"]])
    _stage(v, _row_of(v, "x", "4", "c4", "en"), 4, DIR_A2B)
    was = _entries(v), dict(v._staged), _shown_keys(v)
    tail = "\n머리글이 없는 파일이면 키 열을 해제한 후 다시 설정하세요."
    v.panel_b.table.key_cols_changed.emit((0, 1, 2))
    v.panel_a.table.key_col_changed.emit(0)
    assert boxes == [
        ("키 열 설정", "선택한 열 중 A열은 한쪽 파일에만 있어 키로 설정할 수 없습니다.\n양쪽 파일에 모두 있는 열만 선택하세요." + tail),
        ("키 열 설정", "한쪽 파일에만 있는 열은 키로 설정할 수 없습니다.\n양쪽 파일에 모두 있는 열을 선택하세요." + tail)]
    assert (_entries(v), dict(v._staged), _shown_keys(v)) == was
    assert v._key_cols == (1, 3) and not discard_answer.calls


# ── 7. 열을 위치로 견주는 화면에서 고르기 ───────────────────────────────────────

def _key_values(v):
    """키 열마다 두 파일의 머리글 이름."""
    head = v._diff_matrix[v._key_row]
    return [(head[c][1], head[c][2]) for c in v._key_cols]


@pytest.mark.parametrize("side, cols, want", [
    ("a", (2,), ["Lang"]), ("b", (3,), ["Lang"]), ("a", (0, 2), ["Id", "Lang"]), ("b", (1, 3), ["Id", "Lang"])])
def test_the_picked_column_belongs_to_the_pressed_table(win, tmp_path, side, cols, want):  # noqa: F811
    v = _set(_open(win, tmp_path, LANGS, _shifted()), ())
    assert not v._diff_col_meta
    t = v.panels[side].table
    t._request_keys(cols, t._key_state())
    _settle(v)
    assert _key_values(v) == [(n, n) for n in want] and not v._key_pos and v._diff_col_meta
    assert {n for e in _entries(v) for n in (e[2] if isinstance(e[2], list) else [e[2]])} == set(want)


def test_a_column_without_a_pair_keeps_its_position(win, tmp_path):  # noqa: F811
    v = _set(_open(win, tmp_path, LANGS, _shifted()), ())
    _set(v, (0,), "b")                                       # B 의 Tenant — A 에는 없는 열
    assert v._key_cols == (0,) and v._key_pos and not v._diff_col_meta
    assert _entries(v) == [[0, [0], None]] * 2
    assert _refresh(v)._key_pos and v._key_cols == (0,)
    _set(v, (2,), "a")                                       # 짝이 있는 열을 고르면 다시 이름 기준
    assert not v._key_pos and _key_values(v) == [("Lang", "Lang")]


def test_a_sorted_file_without_headers(win, tmp_path):  # noqa: F811
    rows = [[f"2024-01-0{i}", s, str(i * 10 + k)] for i in range(1, 4) for k, s in enumerate(("N", "S", "W"))]
    other = [r[:] for r in rows[::-1]]
    other[3][2] = "777"
    v = _open(win, tmp_path, rows, other)
    assert v._raw_col_match and any(None in t for t in v._raw_col_match), "이름 짝이 엉뚱한 표여야 한다"
    _set(v, ())
    _set(v, (0, 1))
    assert v._key_pos and v._key_cols == (0, 1) and not v._diff_col_meta
    want = _changed(v)
    assert len([1 for _r, c in want if c == 2]) >= 1
    assert _entries(v) == [[0, [0, 1], None]] * 2
    assert "키 열: A, B" in _parts(_refresh(v))
    assert v._key_pos and v._key_cols == (0, 1) and _changed(v) == want
    v._on_key_row_changed(1)                                 # 자리로 고른 키는 키 행을 옮겨도 그 자리다
    assert _settle(v)._key_cols == (0, 1) and v._key_pos and _entries(v) == [[1, [0, 1], None]] * 2


@pytest.mark.parametrize("blank", [False, True])
def test_a_position_only_one_file_has_is_refused(win, tmp_path, boxes, blank):  # noqa: F811
    """열을 위치로 견주는 화면에서도 한쪽에만 있는 열은 키가 되지 않는다. blank: 이름 짝이 아예 없는 화면."""
    rows = [[f"i{r}", f"s{r}", f"n{r}", f"q{r}"] for r in range(1, 8)]
    if blank:
        rows[0][1] = ""
    v = _open(win, tmp_path, rows, [r[:3] for r in rows[::-1]] if not blank else [rows[0][:3], *[r[:3] for r in rows[:0:-1]]])
    _set(v, ())
    assert bool(v._raw_col_match) != blank and not v._diff_col_meta
    was = _shown_keys(v), _entries(v)
    v._on_key_cols_changed((3,))
    v._on_key_cols_changed((0, 3))
    assert boxes == [("키 열 설정", "한쪽 파일에만 있는 열은 키로 설정할 수 없습니다.\n양쪽 파일에 모두 있는 열을 선택하세요."),
                     ("키 열 설정", "선택한 열 중 D열은 한쪽 파일에만 있어 키로 설정할 수 없습니다.\n"
                                "양쪽 파일에 모두 있는 열만 선택하세요.")]
    assert _ready(v) and (_shown_keys(v), _entries(v)) == was
    _set(v, (0, 2))
    assert v._key_cols == (0, 2) and len(boxes) == 2 and _refresh(v)._key_cols == (0, 2)


def test_a_position_that_left_one_file_is_not_found_again(win, tmp_path):  # noqa: F811
    rows = [[f"i{r}", f"s{r}", f"n{r}"] for r in range(1, 8)]
    v = _set(_open(win, tmp_path, rows, rows[::-1]), ())
    _set(v, (0, 2))
    assert v._key_pos
    _rewrite(v, rows, [r[:2] for r in rows[::-1]])
    assert v._key_cols == (0,) and "⚠ 키 열을 찾을 수 없음: C열(" in v.status.currentMessage()


# ── 8. 준비가 있을 때 ─────────────────────────────────────────────────────────

@pytest.mark.parametrize("cols, side", [((1, 2), "a"), ((0, 1, 2), "a"), ((0,), "b"), ((), "a")])
def test_changing_the_key_asks_once(win, tmp_path, discard_answer, cols, side):  # noqa: F811
    v = _shops(win, tmp_path)
    r, c = min(_changed(v))
    _stage(v, r, c, DIR_A2B)
    was = _shown_keys(v), _entries(v)
    discard_answer.answer = False
    v._on_key_cols_changed(cols, side)
    assert len(discard_answer.calls) == 1
    assert v.status.currentMessage() == "키 변경이 취소되었습니다. 병합 준비가 유지됩니다."
    assert (_shown_keys(v), _entries(v)) == was and v._staged == {(r, c): DIR_A2B} and v._key_cols == (0, 1)
    discard_answer.answer = True
    _set(v, cols, side)
    assert len(discard_answer.calls) == 2 and v._key_cols == cols and not v._staged


# ── 9. 비교가 끝나기 전 ───────────────────────────────────────────────────────

BUSY = "비교가 완료된 후 키 열을 변경하세요."


def test_grouped_keys_wait_for_the_comparison(win, tmp_path):  # noqa: F811
    v = _shops(win, tmp_path)
    v._on_key_cols_changed((0, 1, 2))
    v._on_key_cols_changed((0, 1))                           # 비교 중 — 화면은 아직 옛 표다
    assert v.status.currentMessage() == BUSY and v._key_cols == (0, 1, 2)
    v._on_key_col_changed(1)
    assert v._key_cols == (0, 1, 2)
    v._on_key_row_changed(1)
    assert v.status.currentMessage() == "비교가 완료된 후 키 행을 변경하세요." and v._key_row == 0
    v._on_key_col_changed(-1)                                # 해제는 받는다
    assert _settle(v)._key_cols == ()
    v._on_key_col_changed(0)
    v._on_key_col_changed(1)
    v._on_key_col_changed(2)                                 # 한 열끼리는 마지막 것만 남는다
    assert _settle(v)._key_cols == (2,) and _entries(v) == [[0, 2, "Qty"]] * 2
    assert _parts(v)[0] == "키: 1행 C열"


def test_nothing_is_remembered_while_reading_or_after_a_failed_read(win, tmp_path):  # noqa: F811
    v = _shops(win, tmp_path)
    was = _entries(v)
    v._run_refresh()
    v._on_key_cols_changed((1, 2))
    v._on_key_row_changed(1)
    assert _entries(v) == was and v._key_cols == (0, 1)
    assert _settle(v)._key_cols == (0, 1)
    good = open(_paths(v)[1], "rb").read()
    with open(_paths(v)[1], "wb") as f:
        f.write(b"broken")
    v._run_refresh()
    assert _wait(lambda: not v._load_worker or not v._load_worker.isRunning()) and _wait(lambda: v.refresh_btn.isEnabled())
    v._on_key_cols_changed((1, 2))
    v._on_key_row_changed(1)
    assert _entries(v) == was
    with open(_paths(v)[1], "wb") as f:
        f.write(good)
    assert _refresh(v)._key_cols == (0, 1) and v._key_row == 0


# ── 10 · 11. 기억 ─────────────────────────────────────────────────────────────

def _rewrite(v, a, b):
    for p, rows in zip(_paths(v), (a, b)):
        _book(p, rows)
    return _refresh(v)


def _cols(rows, order):
    return [[r[c] if isinstance(c, int) else (c if i == 0 else f"{c}{i}") for c in order] for i, r in enumerate(rows)]


def test_a_grouped_key_is_found_again_by_name(win, tmp_path):  # noqa: F811
    v = _shops(win, tmp_path)
    a, b = [HEAD, *SHOPS], [HEAD, *_edited()]
    assert _entries(v) == [[0, [0, 1], ["Date", "Store"]]] * 2
    assert len(_changed(v)) == 2 and not v._dropped
    for order, keys in ((["No", 0, 1, 2], (1, 2)), ([2, 1, 0], (1, 2)), ([1, 2, "No", 0], (0, 3))):
        _rewrite(v, _cols(a, order), _cols(b, [c for c in order if c != "No"]))
        assert sorted(_key_values(v)) == [("Date", "Date"), ("Store", "Store")] and len(_changed(v) - {
            (r, c) for r, c in _changed(v) if v._diff_col_meta and None in v._diff_col_meta[c]}) == 2
        assert v._key_cols == keys
    assert _entries(v) == [[0, [0, 1], ["Date", "Store"]]] * 2


def test_two_columns_with_the_same_name(win, tmp_path):  # noqa: F811
    rows = [["#", "Qty", "#"], *[[d, q, s] for d, s, q in SHOPS]]
    b = [rows[0], *rows[:0:-1]]
    v = _set(_open(win, tmp_path, rows, b), (1, 2))
    assert _refresh(v)._key_cols == (1, 2), "둘째 '#' 가 첫째로 옮겨 가지 않는다"
    _set(v, (0, 2))
    assert _refresh(v)._key_cols == (0, 2) and not _changed(v)
    _rewrite(v, _cols(rows, ["No", 0, 1, 2]), _cols(b, ["No", 0, 1, 2]))
    assert v._key_cols == (1, 3)


def test_the_second_of_two_same_names_is_followed(win, tmp_path):  # noqa: F811
    rows = [["Id", "#", "#", "Qty"], *[[d, "x", s, q] for d, s, q in SHOPS]]
    b = [rows[0], *rows[:0:-1]]
    v = _set(_open(win, tmp_path, rows, b), (0, 2))
    assert _entries(v) == [[0, [0, 2], ["Id", ["#", 1, 2]]]] * 2
    _rewrite(v, _cols(rows, ["No", 0, 1, 2, 3]), _cols(b, ["No", 0, 1, 2, 3]))      # 기억한 자리에 첫째 '#' 가 온다
    assert v._key_cols == (1, 3) and not v._dropped and {c for _r, c in _changed(v)} == {0}
    # 같은 이름의 열이 늘거나 줄면 몇 번째인지로도 가릴 수 없다 — 짐작하지 않고 알린다
    for order in (["#", 0, 1, 2, 3], [0, 2, 3]):
        _rewrite(v, _cols(rows, order), _cols(b, order))
        assert len(v._key_cols) == 1 and "⚠ 키 열을 찾을 수 없음: #(" in v.status.currentMessage()
    _rewrite(v, rows, b)
    assert v._key_cols == (0, 2)


def test_a_name_that_became_ambiguous_is_not_guessed(win, tmp_path):  # noqa: F811
    v = _shops(win, tmp_path)
    a, b = [HEAD, *SHOPS], [HEAD, *_edited()]
    twice = [[*r[:1], "Store" if i == 0 else "x", *r[1:]] for i, r in enumerate(a)]
    _rewrite(v, twice, [twice[0], *[[r[0], "x", *r[1:]] for r in b[1:]]])
    assert v._key_cols == (0,) and "⚠ 키 열을 찾을 수 없음: Store(" in v.status.currentMessage()


def test_a_missing_key_column_opens_like_a_new_sheet(win, tmp_path):  # noqa: F811
    v = _shops(win, tmp_path)
    was = _entries(v)
    gone = ["Date", "Shop", "Qty"]
    lost = "⚠ 키 열을 찾을 수 없음: Store(1행 A열을 키로 비교함)"
    _rewrite(v, [gone, *SHOPS], [gone, *_edited()])
    for _ in range(2):
        assert v._key_cols == (0,) and _parts(v)[1] == lost and "내용 기준으로 비교함" in _parts(v)[2]
        assert _entries(v) == was
        _refresh(v)
    _rewrite(v, [["Umsatz"], [], gone, *SHOPS], [["Umsatz"], [], gone, *_edited()])
    assert (v._key_row, v._key_auto) == (2, True), "머리글 행도 처음 여는 시트처럼 찾는다"
    assert "Store(3행 A열을 키로 비교함)" in _parts(v)[1]
    _rewrite(v, [HEAD, *SHOPS], [HEAD, *_edited()])
    assert v._key_cols == (0, 1) and v._key_row == 0 and "키 열: A, B" in _parts(v)
    _rewrite(v, [gone, *SHOPS], [gone, *_edited()])
    _set(v, (2,))                                            # 이 화면에서 새로 고르면 그것으로 덮는다
    assert _entries(v) == [[0, 2, "Qty"]] * 2 and "찾을 수 없음" not in _refresh(v).status.currentMessage()


def test_a_key_column_left_on_one_side_is_not_used(win, tmp_path):  # noqa: F811
    v = _shops(win, tmp_path)
    _rewrite(v, [HEAD, *SHOPS], [["Date", "Qty"], *[[d, q] for d, _s, q in _edited()]])
    assert v._key_cols == (0,) and "⚠ 키 열을 찾을 수 없음: Store(" in v.status.currentMessage()


def test_lost_keys_do_not_leak_from_the_previous_sheet(win, tmp_path):  # noqa: F811
    """키를 고른 시트로 돌아왔을 때 — 다른 시트에 다녀온 사이 열이 없어졌으면 머리글 행도 다시 찾는다."""
    a = {"One": [HEAD, *SHOPS], "Two": [HEAD, *SHOPS]}
    v = _set(_open(win, tmp_path, a, {**a, "One": [HEAD, *_edited()]}), (0, 1))
    _go(v, "Two")
    assert v._key_cols == (0,)
    for p in _paths(v):
        _book(p, {"One": [["Titel"], [], ["Date", "Shop", "Qty"], *SHOPS], "Two": a["Two"]})
    _go(v, "One")
    assert (v._key_row, v._key_cols) == (2, (0,)) and "⚠ 키 열을 찾을 수 없음: Date, Store(3행 A열" in v.status.currentMessage()


def test_the_file_level_memory_has_no_grouped_key(win, tmp_path):  # noqa: F811
    v = _shops(win, tmp_path, (1,))
    assert [prefs.load_last_key(p) for p in _paths(v)] == [(0, 1)] * 2
    _set(v, (1, 2))
    assert [prefs.load_last_key(p) for p in _paths(v)] == [None] * 2
    a, b = _paths(v)
    v3 = win.open_merge3(a, b, a, "")
    assert _wait(lambda: v3.status.currentMessage().startswith("비교 완료"))
    assert v3._key_col == 0
    _set(v, (2,))
    assert [prefs.load_last_key(p) for p in _paths(v)] == [(0, 2)] * 2
    assert prefs.load_last_key_name(a) == "Qty"


# ── 12. 시트 전환 ─────────────────────────────────────────────────────────────

def _go(v, name):
    v.status.showMessage("")
    v.sheet_tabs.setCurrentIndex(v._sheet_names.index(name))
    assert v._current_sheet == name
    return _settle(v)


def _where(v):
    """준비한 칸을 행의 값으로 — 화면 행 번호가 바뀌어도 같은 행인지 본다."""
    return {(tuple(x[1] for x in v._diff_matrix[r]), tuple(x[2] for x in v._diff_matrix[r]), c, d)
            for (r, c), d in v._staged.items()}


@pytest.mark.parametrize("by_pos", [False, True])
def test_a_sheet_with_a_grouped_key_comes_back_as_it_was(win, tmp_path, by_pos):  # noqa: F811
    a1, b1 = SHOPS, _edited()                                # 머리글이 없는 시트
    b1[6][2] = "new6"
    if not by_pos:
        a1, b1 = [HEAD, *a1], [HEAD, *b1]
    two = [["Id", "V"], ["1", "a"], ["2", "b"]]
    v = _open(win, tmp_path, {"One": a1, "Two": two}, {"One": b1, "Two": [two[0], ["1", "a"], ["2", "B"]]})
    _set(v, ())
    _set(v, (0, 1))
    assert v._key_pos == by_pos
    want_key = v._key_row, v._key_cols, v._key_pos
    edits = sorted(rc for rc in _changed(v) if rc[1] == 2 and v._diff_row_meta[rc[0]][0] is not None
                   and v._diff_row_meta[rc[0]][1] is not None and rc[0] > 0)
    down, up = edits[0], edits[-1]
    assert down != up
    _stage(v, *down, DIR_A2B)
    _stage(v, *up, DIR_B2A)
    was, staged = _where(v), dict(v._staged)
    _go(v, "Two")
    assert v._key_cols == (0,) and not v._key_pos
    _go(v, "One")
    assert (v._key_row, v._key_cols, v._key_pos) == want_key and v._staged == staged
    assert _shown_keys(v) == [(0, (0, 1), (0, 1))] * 2 and "키 열: A, B" in _parts(v)
    v._undo()
    assert len(v._staged) == 1
    _stage(v, *up, DIR_B2A)

    _go(v, "Two")
    _stage(v, 2, 1, DIR_A2B)
    v._save_staged("b")
    assert _wait(lambda: "One" in v._sheet_carry) and _settle(v)
    _go(v, "One")
    assert (v._key_row, v._key_cols, v._key_pos) == want_key
    assert _where(v) == {w for w in was if w[3] == DIR_B2A}, "저장하지 않은 방향의 준비는 같은 행에 남는다"


# ── 13. 저장한 뒤 이어 가기 ───────────────────────────────────────────────────

LEDGER = [["Day", "Shop", "Qty", "Memo"], ["d1", "N", "1", "m1"], ["d1", "S", "2", "m2"], ["d2", "N", "3", "m3"],
          ["Total", "", "6", "m4"], ["AbC", "x", "7", "m5"], ["d9", "Z", "8", "m6"], ["d9", "Z", "9", "m7"],
          ["#N/A", "q", "10", "m8"], ["d3", "W", "11", "m9"]]


def test_staged_cells_stay_on_their_rows_after_saving(win, tmp_path):  # noqa: F811
    b = [r[:] for r in LEDGER]
    b[5][0] = "aBc"                                          # 대소문자만 다른 키
    for r in range(1, 10):
        b[r][3] = f"M{r}"
    b = [b[0], ["d0", "new", "0", "only B"], *b[:0:-1]]
    del b[3]                                                 # A 에만 있는 행(#N/A) — 저장하면 B 에 생긴다
    v = _set(_open(win, tmp_path, LEDGER, b), (0, 1))
    rows = {row[2][1] or row[2][2]: r for r, row in enumerate(v._diff_matrix)}
    for qty in ("1", "10"):
        for c in range(4):
            if v._diff_matrix[rows[qty]][c][0] != STATUS_SAME:
                _stage(v, rows[qty], c, DIR_A2B)
    for qty in ("2", "6", "7", "8", "9", "11"):
        _stage(v, rows[qty], 3, DIR_B2A)
    was = {w for w in _where(v) if w[3] == DIR_B2A}
    assert len(was) == 6
    v._save_staged("b")
    assert _wait(lambda: v._shown_token == v._diff_token and "저장 후 다시 비교함" in v.status.currentMessage())
    assert v._key_cols == (0, 1) and _where(v) == was
    assert "해제됨" not in v.status.currentMessage() and "키 열: A, B" in _parts(v)


def test_staged_cells_survive_saving_when_the_key_was_not_found(win, tmp_path):  # noqa: F811
    a = {"One": [HEAD, *SHOPS], "Two": [["Id", "V"], ["1", "a"]]}
    v = _open(win, tmp_path, a, {"One": [HEAD, *_edited()], "Two": [["Id", "V"], ["1", "b"]]})
    for p in _paths(v):
        prefs.save_sheet_keys2(p, "One", 0, (0, 1), ("Date", "Gone"))
    _refresh(v)
    lost = "⚠ 키 열을 찾을 수 없음: Gone(1행 A열을 키로 비교함)"
    assert _parts(v)[1] == lost and v._key_cols == (0,)
    first, *rest = sorted(_changed(v))
    _stage(v, *first, DIR_A2B)
    for rc in rest:
        if rc[0] != first[0]:
            _stage(v, *rc, DIR_B2A)
    left = {w for w in _where(v) if w[3] == DIR_B2A}
    assert left
    v._save_staged("b")
    assert _wait(lambda: v._shown_token == v._diff_token and "저장 후 다시 비교함" in v.status.currentMessage())
    assert _where(v) == left and _parts(v)[1] == lost
    # 떠나 둔 시트로 저장한 뒤 다시 열어도
    row = next(iter(v._staged))[0]
    for rc in v._staged:
        if rc[0] == row:
            v._staged[rc] = DIR_A2B
    left = {w for w in _where(v) if w[3] == DIR_B2A}
    _go(v, "Two")
    _stage(v, 1, 1, DIR_A2B)
    v._save_staged("b")
    assert _wait(lambda: "One" in v._sheet_carry) and _settle(v)
    _go(v, "One")
    assert _where(v) == left and _parts(v)[1] == lost


def _save(v, side):
    v.status.showMessage("")
    v._save_staged(side)
    assert _wait(lambda: v._shown_token == v._diff_token and "저장 후 다시 비교함" in v.status.currentMessage())
    return _settle(v)


TITLE = ["Umsatz"]


def _renamed(win, tmp_path, name, top=(), sheets=False):  # noqa: F811
    """둘째 키 열의 이름만 다른 두 파일. 머리글 B→A 와 값 A→B 를 준비해 둔 화면과, 저장한 뒤에 남아야 할 준비."""
    a, b = [*top, HEAD, *SHOPS], [*top, ["Date", name, "Qty"], *_edited()]
    if sheets:
        two = [["Id", "V"], ["1", "a"]]
        a, b = {"One": a, "Two": two}, {"One": b, "Two": [two[0], ["1", "b"]]}
    v, kr = _open(win, tmp_path, a, b), len(top)
    v._on_key_row_changed(kr)
    _set(_settle(v), (0, 1))
    assert v._key_row == kr
    assert _entries(v) == [[kr, [0, 1], ["Date", "Store"]], [kr, [0, 1], ["Date", name]]]
    values = [rc for rc in _changed(v) if rc[0] > kr]
    assert len(values) == 2
    for rc in values:
        _stage(v, *rc, DIR_A2B)
    _stage(v, kr, 1, DIR_B2A)
    return v, {w for w in _where(v) if w[3] == DIR_A2B}


@pytest.mark.parametrize("name, top", [("Shop", ()), ("STORE", ()), ("Shop", (TITLE,))])
def test_saving_the_other_header_keeps_the_grouped_key(win, tmp_path, name, top):  # noqa: F811
    v, left = _renamed(win, tmp_path, name, top)
    _save(v, "a")
    assert v._key_cols == (0, 1) and _where(v) == left and "해제됨" not in v.status.currentMessage()
    want = [[len(top), [0, 1], ["Date", name]]] * 2
    assert _entries(v) == want, "새 머리글로 고쳐 적는다"
    assert _refresh(v)._key_cols == (0, 1)
    a, b = _paths(v)
    other = _book(tmp_path / "c.xlsx", [*top, ["Date", name, "Qty"], *SHOPS])
    for pair in ((b, a), (a, other), (other, b)):
        v = _settle(win.open_file_compare(*pair))
        assert v._key_cols == (0, 1) and v._key_row == len(top) and "키 열: A, B" in _parts(v), pair


def test_saving_a_header_when_only_the_written_file_remembers(win, tmp_path):  # noqa: F811
    v, left = _renamed(win, tmp_path, "Shop")
    prefs._update_prefs(lambda c: c["last_sheet_keys"].pop(prefs._sheet_key_id(_paths(v)[1], v._current_sheet)) and None)
    _save(v, "a")
    assert v._key_cols == (0, 1) and _where(v) == left
    assert _entries(v) == [[0, [0, 1], ["Date", "Shop"]], None] and _refresh(v)._key_cols == (0, 1)


def test_the_header_saved_into_b_is_remembered_for_b(win, tmp_path):  # noqa: F811
    v, _left = _renamed(win, tmp_path, "Shop")
    v._staged[(0, 1)] = DIR_A2B
    _save(v, "b")
    assert v._key_cols == (0, 1) and _entries(v) == [[0, [0, 1], ["Date", "Store"]]] * 2


def test_the_header_saved_from_another_sheet_is_remembered(win, tmp_path):  # noqa: F811
    v, left = _renamed(win, tmp_path, "Shop", sheets=True)
    _go(v, "Two")
    _stage(v, 1, 1, DIR_B2A)
    v._save_staged("a")
    assert _wait(lambda: "One" in v._sheet_carry) and _settle(v)
    _go(v, "One")
    assert v._key_cols == (0, 1) and _where(v) == left
    assert _entries(v) == [[0, [0, 1], ["Date", "Shop"]]] * 2 and _refresh(v)._key_cols == (0, 1)


def test_names_differing_between_the_files_open_either_way(win, tmp_path):  # noqa: F811
    v, _left = _renamed(win, tmp_path, "Shop")
    v._staged.clear()
    v = _settle(win.open_file_compare(*_paths(v)[::-1]))
    assert v._key_cols == (0, 1) and _entries(v)[0] == [0, [0, 1], ["Date", "Shop"]]


def test_a_renamed_column_is_not_taken_from_the_other_memory(win, tmp_path):  # noqa: F811
    """A 의 열 이름만 바뀌면 B 의 기억으로 넘어가지 않고 알린다 — 기억은 그대로라 이름이 돌아오면 되살아난다."""
    v = _shops(win, tmp_path)
    was = _entries(v)
    _rewrite(v, [["Date", "Shop", "Qty"], *SHOPS], [HEAD, *_edited()])
    assert v._key_cols == (0,) and "⚠ 키 열을 찾을 수 없음: Store(" in v.status.currentMessage() and _entries(v) == was
    _rewrite(v, [HEAD, *SHOPS], [HEAD, *_edited()])
    assert v._key_cols == (0, 1)


def test_a_key_picked_on_the_detected_header_is_kept(win, tmp_path):  # noqa: F811
    """저절로 찾은 머리글 화면의 열 짝(auto_key)이 match_columns 와 다른 파일 — 다시 읽어도 같은 짝으로 키를 찾는다."""
    rows = [[str(100 + i // 2), f"k{i % 4}", "ko" if i % 2 else "en", str(i * 10)] for i in range(12)]
    a = [TITLE, ["Id", "Kind", "Lang", "Qty"], *rows]
    b = [TITLE, ["Id", "Kind", "Language", "Qty", "Note"], *[[*r, "z"] for r in rows[::-1]]]
    b[4][3], b[8][3] = "777", "999"
    v = _open(win, tmp_path, a, b)
    assert v._key_row == 1 and v._raw_col_match != diff_view.match_columns(a, b, 1), "전제: 두 짝이 다르다"
    _set(v, (0, 2))
    was, pairs = _changed(v), v._raw_col_match
    for _ in range(2):
        _refresh(v)
        assert (v._key_row, v._key_cols, v._raw_col_match) == (1, (0, 2), pairs) and _changed(v) == was
    one, two = sorted(rc for rc in was if rc[0] > 1 and rc[1] == 3)
    _stage(v, *one, DIR_A2B)
    _stage(v, *two, DIR_B2A)
    left = {w for w in _where(v) if w[3] == DIR_B2A}
    _save(v, "b")
    assert (v._key_row, v._key_cols) == (1, (0, 2)) and _where(v) == left


# ── 14. 키 행 ─────────────────────────────────────────────────────────────────

def test_the_key_row_moves_with_the_same_file_columns(win, tmp_path):  # noqa: F811
    a = [["t", "", ""], ["ID", "Name", "Val"], ["2", "n2", "q"]]
    b = [["t", "", "", ""], ["New", "ID", "Name", "Val"], ["z", "2", "n2", "Q"]]
    v = _open(win, tmp_path, a, [r[1:] if i else ["t", "", ""] for i, r in enumerate(b)])
    v._on_key_row_changed(0)
    _settle(v)
    _set(v, (0, 1))
    v._on_key_row_changed(1)
    _settle(v)
    assert (v._key_row, v._key_cols) == (1, (0, 1)) and _entries(v) == [[1, [0, 1], ["ID", "Name"]]] * 2
    # 열이 끼어 화면 열 번호가 달라져도 같은 파일 열이다
    v = _open(win, tmp_path, [["K1", "K2", "V"], ["ID", "Name", "Val"], ["2", "n2", "q"]],
              [["New", "K1", "K2", "V"], ["x", "ID", "Name", "Val"], ["z", "2", "n2", "Q"]], "s")
    _set(v, (0, 1))
    assert v._key_cols == (1, 2)
    v._on_key_row_changed(1)
    assert _key_values(_settle(v)) == [("ID", "ID"), ("Name", "Name")] and v._key_row == 1


def test_a_key_row_that_splits_a_key_column_is_refused(win, tmp_path, boxes, discard_answer):  # noqa: F811
    v = _open(win, tmp_path, [["ID", "Name", "Val"], ["x", "ka", "p"], ["2", "n2", "q"]],
              [["ID", "New", "Name", "Val"], ["x", "z", "kb", "p"], ["2", "z", "n2", "Q"]])
    _set(v, tuple(c for c, t in enumerate(v._diff_col_meta) if None not in t)[:2])
    _stage(v, 2, len(v._diff_matrix[0]) - 1, DIR_A2B)
    was = _entries(v), dict(v._staged), _shown_keys(v), v._raw_col_match, v._key_cols
    v._on_key_row_changed(1)
    assert boxes == [("키 행 설정", "선택한 행을 키 행으로 설정하면 키 열 중 일부가 한쪽 파일에만 있는 열이 됩니다.\n"
                                 "키 열을 해제한 후 키 행을 설정하세요.")]
    assert (_entries(v), dict(v._staged), _shown_keys(v), v._raw_col_match, v._key_cols) == was
    assert not discard_answer.calls and v._key_row == 0
    _set(v, ())
    v._on_key_row_changed(1)                                 # 키를 해제하면 옮길 수 있다
    assert _settle(v)._key_row == 1


@pytest.mark.parametrize("keys, old, new, want", [
    ((), None, [(0, 0)], ()),
    ((1,), [(0, 0), (1, 2)], [(0, 0), (None, 1), (1, 2)], (2,)),
    ((1,), [(0, 0), (1, 2)], [(0, 0), (1, None), (None, 2)], (1,)),       # 한 열은 A 열을 따라간다(v240)
    ((1,), [(0, 0), (1, None)], None, (1,)),
    ((5,), [(0, 0)], [(0, 0)], (5,)),
    ((0, 1), [(0, 0), (1, 2)], [(0, 0), (1, None), (None, 2)], None),
    ((0, 1), [(0, 0), (1, 1)], [(None, 0), (0, 1), (1, None)], None),     # 두 키가 한 열로 모인다
    ((0, 1), [(0, 0), (1, 2)], None, None),
    ((0, 5), [(0, 0)], [(0, 0)], None),
    ((0, 2), [(0, 0), (None, 1), (1, 2)], [(1, 2), (0, 0)], (0, 1)),
])
def test_following_key_columns(win, tmp_path, keys, old, new, want):  # noqa: F811
    v = win.open_file_compare("", "")
    v._set_key(0, keys)
    assert v._followed_keys(old, new) == want


# ── 15. JSON ──────────────────────────────────────────────────────────────────

def test_json_paths_are_shown_in_the_first_key_column(win, tmp_path):  # noqa: F811
    recs = [{"d": d, "s": s, "q": q} for d, s, q in SHOPS]
    other = [dict(r) for r in recs[::-1]]
    other[0]["q"] = "new"
    pair = []
    for n, ver, rs in (("a", 1, recs), ("b", 2, other)):
        pair.append(str(tmp_path / f"{n}.json"))
        with open(pair[-1], "w", encoding="utf-8") as f:
            json.dump({"version": ver, "rows": rs}, f)
    v = _settle(win.open_file_compare(*pair))

    def path_cols():
        hits = [row for row in v._diff_matrix if any("version" in (c[1] or "") for c in row)]
        assert len(hits) == 1
        return [c for c, x in enumerate(hits[0]) if "version" in (x[1] or "")]
    _set(v, (1, 2))
    assert path_cols() == [1]
    _set(v, (0, 1))
    assert path_cols() == [0] and len({r for r, _c in _changed(v)}) == 2 and not v._dropped
    _set(v, (1,))
    assert path_cols() == [1]
    _set(v, ())
    assert path_cols() == [0]


# ── 16. 상태바 ────────────────────────────────────────────────────────────────

def test_status_bar_names_every_key_column(win, tmp_path):  # noqa: F811
    v = _shops(win, tmp_path)
    usage = "셀 선택 후 우클릭 → 병합 준비 → 저장"
    assert _parts(v) == ["키: 1행 A, B열", "수정된 셀 2개", "10행 × 3열", usage]
    assert _parts(_refresh(v)) == ["비교 완료: 수정된 셀 2개", "키 열: A, B", "10행 × 3열", usage]
    _set(v, (0,))
    dup = "⚠ 키가 중복되거나 비어 있는 행 12개는 내용 기준으로 비교함(열 머리글 우클릭 → 키 열에 추가)"
    assert _parts(v)[0] == "키: 1행 A열" and _parts(v)[2] == dup
    assert _parts(_refresh(v))[1:3] == [dup, "12행 × 3열"]

    v = _langs(win, tmp_path, "x")
    assert _parts(v)[0] == "키: 1행 A: A, C열 / B: B, D열"
    assert _parts(_refresh(v))[1] == "키 열: A: A, C / B: B, D"
    _set(v, (3,))
    assert _parts(v)[0] == "키: 1행 A:C열 / B:D열"
    assert not any(x.startswith("키 열") for x in _parts(_refresh(v)))
    _set(v, ())
    assert _parts(v)[0] == "키: 행 순서(키 없음)"


def test_the_key_note_comes_right_after_the_warnings(win, tmp_path):  # noqa: F811
    rows = [HEAD, *SHOPS, SHOPS[0][:2] + ["again"]]
    v = _refresh(_set(_open(win, tmp_path, rows, [HEAD, *_edited()]), (0, 1)))
    parts = _parts(v)
    assert parts[1].startswith("⚠ 키가 중복되거나") and parts[2] == "키 열: A, B"


# ── 17. 소스 ──────────────────────────────────────────────────────────────────

def test_only_single_key_screens_read_the_first_key_column():
    """_key_col 은 첫 키 열만 준다 — 새 코드가 무심코 읽으면 묶은 키의 나머지 열이 빠진다."""
    def reads(mod):
        with open(mod.__file__, encoding="utf-8") as f:
            return [x.strip() for x in f if re.search(r"\._key_col\b", x)]
    assert reads(diff_view) == [] and reads(diff_model) == []
    assert reads(widgets) == ["elif col == host._key_col:", "if col == self._key_col:"]
