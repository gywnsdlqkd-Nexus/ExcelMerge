# -*- coding: utf-8 -*-
"""여러 열을 묶은 키 — 행 짝짓기 · 중복 키 수 · 제외 열 · 시트별 기억(v241). 화면은 쓰지 않는다.

모두 합성 데이터다. 묶은 키의 기준은 하나다: 키 열들의 값을 한 칸에 이어 적은 표를 그 한 열로 비교한 것과 같다.
"""
import json
import os
import random

import pytest

from excelmerge import prefs, staging
from excelmerge.constants import STATUS_SAME, ErrorText
from excelmerge.diff_engine import (compute_diff, count_dropped_key_rows, file_keys, join_key, key_cols, match_columns,
                                    match_key, one_key, usable_col_meta)
from excelmerge.loaders import clear_values_cache, load_json_as_matrix, with_extra_keys

NA = ErrorText("#N/A")


def _diff(a, b, key_col, key_row=0, col_meta=None):
    """(바뀐 셀 {(행, 열): (A, B)}, 행 짝, 내용으로 짝지은 행, 중복 · 빈 키 행 수)"""
    cm = usable_col_meta(col_meta or match_columns(a, b, key_row), key_col)
    by: set = set()
    m, meta = compute_diff(a, b, key_col, key_row, cm, by)
    changed = {(r, c): x[1:] for r, row in enumerate(m) for c, x in enumerate(row) if x[0] != STATUS_SAME}
    return changed, meta, by, count_dropped_key_rows(a, b, key_col, key_row, cm)


# ── 키 글자와 키 인수 ─────────────────────────────────────────────────────────

def test_joined_key_keeps_cell_boundaries():
    assert join_key(("a", "bc")) != join_key(("ab", "c"))
    assert join_key(("a", "")) != join_key(("", "a"))
    parts = ["", "a", "\x1e", "\x1f", "\x1e0", "\x1e1", "0", "1", "a\x1f", "\x1fa", "\x1f\x1e", "\x1e\x1f"]
    tuples = [(x, y) for x in parts for y in parts] + [(x, y, z) for x in parts for y in parts for z in parts]
    tuples = [t for t in tuples if any(t)]
    assert len({join_key(t) for t in tuples}) == len(tuples)


def test_joined_key_of_blank_and_error_cells():
    assert join_key(("", "")) == join_key((NA, "")) == join_key((NA, ErrorText("#REF!"))) == ""
    assert join_key((NA, "x")) == join_key(("", "x")) != ""
    assert join_key(("#N/A", "")) != ""                      # 글자로 적힌 것은 값이다


def test_joined_key_never_starts_with_another_mark():
    # \x00 = 설명 행(내용 짝), \x01 = JSON 의 표 밖 항목
    for first in ("\x00sub-head0", "\x01version", "", "x"):
        assert join_key((first, "k"))[0] not in "\x00\x01"


def test_joined_key_boundaries_survive_case_folding():
    assert match_key(join_key(("ß", "1"))) == match_key(join_key(("SS", "1")))
    assert match_key(join_key(("ß", "1"))) != match_key(join_key(("s", "s1")))


@pytest.mark.parametrize("given, cols, shape", [
    (-1, (), -1), (-2, (), -1), (None, (), -1), ((), (), -1), ([], (), -1), ((-1,), (), -1),
    (0, (0,), 0), (3, (3,), 3), ((3,), (3,), 3), ([3], (3,), 3), ((2, 2), (2,), 2),
    ((0, 1), (0, 1), (0, 1)), ([1, 0], (1, 0), (1, 0)), ((4, 1, 4), (4, 1), (4, 1))])
def test_key_argument_shapes(given, cols, shape):
    assert key_cols(given) == cols
    assert one_key(given) == shape and type(one_key(given)) is type(shape)


SHOPS = [["Date", "Store", "Qty"]] + [[f"2024-01-0{d}", s, f"{d}{n}"]
                                      for d in (1, 2, 3) for n, s in enumerate(("North", "South", "West"))]


def _reversed_with_two_edits():
    rows = [list(r) for r in SHOPS]
    rows[2][2], rows[5][2] = "99", "98"
    return rows[:1] + rows[:0:-1]


def test_one_column_key_is_the_same_in_every_shape():
    a, b = SHOPS, _reversed_with_two_edits()
    assert _diff(a, b, 2) == _diff(a, b, (2,)) == _diff(a, b, [2])
    assert _diff(a, b, -1) == _diff(a, b, ()) == _diff(a, b, -2)
    assert _diff(a, b, (0, 1)) == _diff(a, b, (1, 0)) == _diff(a, b, [0, 1])
    same = [["K"], ["x"], ["x"]]
    assert [count_dropped_key_rows(same, same, k) for k in (0, (0,), -1, (), None, -2)] == [2, 2, 0, 0, 0, 0]


# ── 행 짝짓기 ────────────────────────────────────────────────────────────────

def test_date_and_store_together_find_every_row():
    b = _reversed_with_two_edits()
    changed, _meta, by, dropped = _diff(SHOPS, b, 0)
    assert len(changed) == 12 and by and dropped == 12       # 날짜만으로는 다른 매장끼리 견준다
    changed, meta, by, dropped = _diff(SHOPS, b, (0, 1))
    assert changed == {(2, 2): ("11", "99"), (5, 2): ("21", "98")}
    assert meta == [(0, 0)] + [(i, 10 - i) for i in range(1, 10)]
    assert by == set() and dropped == 0


def test_random_tables_with_a_unique_joined_key():
    for seed in range(200):
        r = random.Random(seed)
        nk = r.choice((2, 2, 3))
        names = [f"K{i}" for i in range(nk)] + [f"V{i}" for i in range(r.randint(1, 4))]
        size = r.randint(3, 5)
        pool = [tuple(f"{'kpq'[i]}{(n // size ** i) % size}" for i in range(nk)) for n in range(size ** nk)]
        r.shuffle(pool)
        half = len(pool) * 2 // 3
        a_rows = {k: [str(r.randint(0, 4)) for _ in names[nk:]] for k in pool[:half]}
        b_rows = {k: [v if r.random() > 0.2 else v + "x" for v in vals]
                  for k, vals in a_rows.items() if r.random() > 0.15}
        b_rows.update({k: [str(r.randint(0, 4)) for _ in names[nk:]] for k in pool[half:half + r.randint(0, 4)]})
        order = list(range(len(names)))
        r.shuffle(order)                                     # B 는 열 순서도 다르다
        b_keys = list(b_rows)
        r.shuffle(b_keys)
        a = [names] + [list(k) + v for k, v in a_rows.items()]
        b = [[names[c] for c in order]] + [[(list(k) + b_rows[k])[c] for c in order] for k in b_keys]
        cm = [(c, order.index(c)) for c in range(len(names))]

        changed, meta, by, dropped = _diff(a, b, tuple(range(nk)), col_meta=cm)
        a_at, b_at = ({k: i for i, k in enumerate(rows, 1)} for rows in (a_rows, b_keys))
        assert set(meta) == {(0, 0)} | {(a_at.get(k), b_at.get(k)) for k in {*a_at, *b_at}}, seed
        assert by == set() and dropped == 0, seed
        want = {(k, c): (va, vb) for k in a_rows if k in b_rows
                for c, (va, vb) in enumerate(zip(a_rows[k], b_rows[k]), nk) if va != vb}
        got = {(tuple(a[meta[y][0]][:nk]), c): v for (y, c), v in changed.items() if None not in meta[y]}
        assert got == want, seed


def _random_pair(r, kind):
    """키 2~3열 + 값 열(다시 매긴 번호 열이 있을 수 있다)의 두 표. kind: 유일 · 대소문자 · 중복 · 빈 칸.

    대소문자는 첫 키 열에서만 바꾼다. 겹치는 키를 내용으로 짝지을 때는 첫 키 열의 글자까지 견주므로, 둘째 열의
    대소문자가 다르면 결합 열로는 '다른 칸' 이지만 묶은 키로는 아니다(둘째 열은 견주지 않는다)."""
    nk, nv, n = r.choice((2, 2, 3)), r.randint(2, 5), r.randint(4, 25)
    spread = 40 if kind == "unique" else r.choice((2, 3, 5))

    def key():
        k = [f"{r.choice('qQ') if kind == 'case' and not i else 'q'}{r.randint(1, spread)}" for i in range(nk)]
        return ["" if kind == "blank" and r.random() < 0.35 else v for v in k]

    def values():
        return [r.choice((str(r.randint(0, 3)), str(r.randint(0, 9999)), "", f"name{r.randint(0, 99)}"))
                for _ in range(nv)]
    a = [key() + values() for _ in range(n)]
    if kind == "unique":
        a = list({tuple(x[:nk]): x for x in a}.values())
    b = [list(x) for x in a if r.random() > 0.15]
    for x in b:
        if r.random() < 0.35:
            x[nk + r.randrange(nv)] = values()[0]
        if kind == "case" and r.random() < 0.3:
            x[0] = x[0].swapcase()
    for _ in range(r.randint(0, 3)):
        b.insert(r.randint(0, len(b)), key() + values())
    if r.random() < 0.3:
        r.shuffle(b)
    head = [f"K{i}" for i in range(nk)] + [f"V{i}" for i in range(nv)]
    if r.random() < 0.4:
        head[nk] = "No"
        for t in (a, b):
            for i, x in enumerate(t, 1):
                x[nk] = str(i)
    first = r.randrange(nk + nv - (nk - 1))                  # 키 열이 맨 앞이 아니고 떨어져 있어도 된다
    slots = [first] + sorted(r.sample(range(first + 1, nk + nv), nk - 1))
    rest = iter(range(nk, nk + nv))
    order = [slots.index(c) if c in slots else next(rest) for c in range(nk + nv)]
    return [[[row[c] for c in order] for row in [head] + t] for t in (a, b)], tuple(slots)


@pytest.mark.parametrize("kind", ["unique", "case", "repeated", "blank"])
def test_joined_key_equals_one_combined_column(kind):
    by_content = 0
    for seed in range(120):
        tables, keys = _random_pair(random.Random(f"{kind}{seed}"), kind)

        def combine(t):
            out = []
            for i, row in enumerate(t):
                parts = [row[c] for c in keys]
                row = list(row)
                row[keys[0]] = "K" if i == 0 else "|".join(parts) if any(parts) else ""
                out.append([v for c, v in enumerate(row) if c not in keys[1:]])
            return out
        _c, meta, by, dropped = _diff(*tables, keys)
        _c, meta1, by1, dropped1 = _diff(*map(combine, tables), keys[0])
        assert (meta, by, dropped) == (meta1, by1, dropped1), (kind, seed)
        by_content += bool(by)
    assert by_content > 20 or kind == "unique"               # 내용으로 짝짓는 길을 실제로 지났다


def test_rows_sharing_only_the_key_are_not_paired():
    # 키 두 칸이 같은 것은 묶음이 같아서다 — 네 칸 가운데 두 칸이 같다고 짝지으면 상관없는 두 행이 한 행이 된다
    a = [["Date", "Store", "Item", "Memo"],
         ["d1", "North", "pen", "red"], ["d1", "North", "cup", "blue"], ["d2", "North", "ink", "new"]]
    b = [a[0], a[1], ["d1", "North", "lamp", "tall"], a[3]]
    _changed, meta, _by, _dropped = _diff(a, b, (0, 1))
    assert (1, 1) in meta and (3, 3) in meta
    assert (2, None) in meta and (None, 2) in meta


def test_id_like_column_next_to_the_keys_pairs_repeated_rows():
    # 겹치는 키 안에서는 첫 키 열 오른쪽의 고유한 번호로 짝짓는다. 이름이 ID 여도 키 열(StoreID)은 그 번호가 아니다
    a = [["Date", "StoreID", "Slip", "Item", "Memo"],
         ["d1", "s1", "105", "pen", "red"], ["d1", "s1", "207", "cup", "blue"], ["d2", "s1", "311", "ink", "new"]]
    b = [a[0], a[2][:3] + a[1][3:], a[3]]                    # 첫 전표를 지우고 둘째 전표를 고쳤다
    _changed, meta, by, _dropped = _diff(a, b, (0, 1))
    assert meta == [(0, 0), (1, None), (2, 1), (3, 2)] and by == {1, 2}


def test_case_of_joined_keys():
    head = ["K1", "K2", "V"]
    a = [head, ["AbC", "x", "1"], ["aBc", "x", "2"]]
    b = [head, ["aBc", "x", "2"], ["AbC", "x", "9"]]
    changed, meta, by, dropped = _diff(a, b, (0, 1))         # 대소문자가 두 행을 가른다 — 적힌 그대로
    assert meta == [(0, 0), (1, 2), (2, 1)] and changed == {(1, 2): ("1", "9")}
    assert by == set() and dropped == 0
    a = [head, ["AbC", "x", "1"], ["aBc", "y", "2"]]         # 묶으면 헷갈릴 것이 없다 — 대소문자를 무시
    b = [head, ["ABC", "Y", "2"], ["abc", "X", "1"]]
    _changed, meta, by, dropped = _diff(a, b, (0, 1))
    assert meta == [(0, 0), (1, 2), (2, 1)] and by == set() and dropped == 0


def test_partly_blank_joined_key_is_a_key():
    head = ["Region", "Store", "Qty"]
    a = [head, ["R1", "North", "1"], ["R1", "", "5"], ["Total", "", "6"], ["", NA, "x"], ["", "", "y"]]
    b = [head, ["Total", "", "8"], ["R1", "", "5"], ["R1", "North", "1"]]
    changed, meta, by, dropped = _diff(a, b, (0, 1))
    assert dropped == 2                                      # 모든 키 칸이 비거나 오류인 두 행만
    assert {(1, 3), (2, 2), (3, 1)} <= set(meta)
    assert {meta[r] for r in by} == {(4, None), (5, None)}
    assert changed[(meta.index((3, 1)), 2)] == ("6", "8")
    _changed, _meta, by, dropped = _diff(a[:4], b, (0, 1))
    assert by == set() and dropped == 0


def test_every_key_column_must_be_in_both_files():
    cm = [(0, 2), (1, 0), (2, None), (None, 1)]
    for key in (0, 1, (0, 1), (1, 0), [1]):
        assert usable_col_meta(cm, key) is cm
    for key in (2, 3, (0, 2), (1, 3), (0, 4), 4, -1, (), None):
        assert usable_col_meta(cm, key) is None
    assert file_keys(cm, 0) == (0, 2) and file_keys(cm, (0,)) == (0, 2)
    assert file_keys(cm, (0, 1)) == ((0, 1), (2, 0))
    assert file_keys(cm, (1, 0)) == ((1, 0), (0, 2))
    assert file_keys(None, (0, 1)) == ((0, 1), (0, 1))
    assert file_keys(None, 3, 3) == (3, 3, 3)
    assert file_keys([(0, 1, 2), (3, 4, 5)], (0, 1), 3) == ((0, 3), (1, 4), (2, 5))
    # 표보다 오른쪽의 키 열 — 겹치는 키가 있어도 그 칸을 빈 칸으로 보고 비교한다
    a = [["K", "V"], ["1", "a"], ["1", "b"], ["2", "c"]]
    assert _diff(a, a, (0, 9))[0] == {}


@pytest.mark.parametrize("repeated", [False, True])
def test_json_items_outside_the_table_match_by_path_only(tmp_path, repeated):
    def load(name, qty, **extra):
        rows = [{"Shop": "", "Item": "$.version", "Qty": qty}, {"Shop": "N", "Item": "pen", "Qty": "1"},
                {"Shop": "N", "Item": "cup", "Qty": "2"}]
        rows += [dict(rows[1], Qty="7")] * repeated          # 겹치는 키 — 내용으로 짝짓는 길
        p = tmp_path / name
        p.write_text(json.dumps({**extra, "rows": rows}), encoding="utf-8")
        clear_values_cache()
        return with_extra_keys(load_json_as_matrix(str(p)), 1)
    a = load("a.json", "5", version=1, owner="kim")
    b = load("b.json", "6", owner="lee", version=1, note="n")
    n = len(a) - a.extra_rows
    assert (a.extra_rows, b.extra_rows, a.path_col) == (2, 3, 1)
    _changed, meta, by, dropped = _diff(a, b, (0, 1))
    pairs = {(a[i][1] if i is not None else None, b[j][1] if j is not None else None)
             for i, j in meta if (i or 0) >= n or (j or 0) >= n}
    assert pairs == {("$.version", "$.version"), ("$.owner", "$.owner"), (None, "$.note")}
    assert all((i >= n) == (j >= n) for i, j in meta if None not in (i, j))
    assert dropped == 2 * repeated and bool(by) == repeated


def _described(*rows):
    """2단 머리글 표 — 설명 행 아래에 키가 겹치는 본문이 있어 내용으로 짝짓는 길로 간다."""
    return [["K1", "K2", "Count", "Memo"], *map(list, rows),
            ["1", "a", "10", "p"], ["1", "a", "20", "q"], ["2", "b", "30", "r"], ["3", "b", "40", "s"]]


def test_description_row_with_edited_key_cells_stays_in_place():
    a = _described(["날짜", "매장", "int32", "메모"])
    b = _described(["일자", "지점", "int32", "메모"])
    changed, meta, _by, _dropped = _diff(a, b, (0, 1))
    assert (1, 1) in meta
    assert changed == {(1, 0): ("날짜", "일자"), (1, 1): ("매장", "지점")}


def test_swapped_description_keys_are_a_moved_row():
    one, two = ["날짜", "매장", "int32", "메모"], ["Date", "Store", "정수", "설명"]
    a = _described(one, two)
    b = _described(two[:2] + one[2:], one[:2] + two[2:])     # 두 줄의 키가 서로 바뀌었다 — 자리로 짝짓지 않는다
    _changed, meta, _by, _dropped = _diff(a, b, (0, 1))
    assert {(1, 2), (2, 1)} <= set(meta)


# ── 제외 열 · 워커 ────────────────────────────────────────────────────────────

def test_no_key_column_can_be_excluded():
    assert staging.excludable_cols([0, 1, 2, 3], (0, 2), {3}) == [1]
    assert staging.excludable_cols([0, 1, 2, 3], 2, set()) == [0, 1, 3]
    assert staging.excludable_cols([0, 1, 2], -1, {1}) == [0, 2]


def test_worker_passes_the_joined_key_through(qapp):
    from excelmerge.workers import DiffWorker
    a, b = SHOPS + [SHOPS[1]], _reversed_with_two_edits()
    cm = match_columns(a, b, 0)
    got, errors = [], []
    w = DiffWorker(a, b, (0, 1), 0, {2}, 7, "load", col_meta=cm)
    w.done.connect(lambda *args: got.append(args))
    w.error.connect(errors.append)
    w.run()
    assert not errors and len(got) == 1
    token, matrix, meta, used, _masks, n_changed, dropped, mode, by = got[0]
    want: set = set()
    assert (matrix, meta) == compute_diff(a, b, (0, 1), 0, cm, want)
    assert (token, mode, used, by) == (7, "load", cm, want)
    assert dropped == 1 == count_dropped_key_rows(a, b, (0, 1), 0, cm)
    only_a = sum(1 for x in meta if x[1] is None)
    assert only_a == 1 and n_changed == 2                    # 수량(제외) 말고는 A 에만 있는 행의 두 키 칸뿐


# ── 시트별 기억 ───────────────────────────────────────────────────────────────

def _entry(path, sheet="S"):
    with open(os.path.join(os.environ["APPDATA"], "ExcelMerge", "prefs.json"), encoding="utf-8") as f:
        return json.load(f)["last_sheet_keys"][os.path.abspath(path) + "|" + sheet]


@pytest.mark.parametrize("saved, entry, one", [
    ((0, (2,), ("Qty",)), [0, 2, "Qty"], (0, 2, "Qty")),
    ((0, (), ()), [0, -1, ""], (0, -1, "")),
    ((0, (0, 1), ("Date", "Store")), [0, [0, 1], ["Date", "Store"]], None),
    ((0, (0, 2), ("Id", ("#", 1, 2))), [0, [0, 2], ["Id", ["#", 1, 2]]], None),       # 같은 이름이 둘인 열의 둘째
    ((3, (0, 1), None), [3, [0, 1], None], None),
    ((0, (2,), None), [0, [2], None], None)])
def test_sheet_memory_round_trip(tmp_path, saved, entry, one):
    p = str(tmp_path / "a.xlsx")
    prefs.save_sheet_keys2(p, "S", *saved)
    assert _entry(p) == entry
    assert prefs.load_sheet_keys2(p, "S") == saved
    assert prefs.load_sheet_key2(p, "S") == one              # 목록을 모르는 이전 버전도 이렇게 읽는다
    assert prefs.load_sheet_keys2(p, "T") is None
    if one:
        prefs.save_sheet_key2(p, "T", *one)
        assert _entry(p, "T") == entry


def test_row_order_is_remembered_even_without_names(tmp_path):
    p = str(tmp_path / "a.xlsx")
    prefs.save_sheet_keys2(p, "S", 1, (), None)
    assert prefs.load_sheet_keys2(p, "S") == (1, (), ())


@pytest.mark.parametrize("bad", [
    [0, [0, 1], ["Date"]], [0, [0, -1], ["Date", "Store"]], [0, [1, 1], ["Date", "Date"]], [0, [], []], [0, [], None],
    [0, [2], ["Qty"]], [0, [0, 1], ["Date", 3]], [0, [0, "1"], None], [0, [0, True], None], [0, [0, 1], "Date"],
    [0, [0, 1], ["Id", ["#", 1]]], [0, [0, 1], ["Id", ["#", "1", 2]]], [0, [0, 1], ["Id", [1, 1, 2]]],
    [0, [20000, 1], None], [0, [1, 20000], ["", ""]], [0, [1, 18278], ["Id", "Lang"]],     # 열 문자로 적을 수 없는 번호
    [-1, [0, 1], None], [None, [0, 1], None], [0, [0, 1]], "x", None])
def test_malformed_sheet_memory_is_no_memory(tmp_path, bad):
    p = str(tmp_path / "a.xlsx")
    prefs._update_prefs(lambda c: c.update(last_sheet_keys={os.path.abspath(p) + "|S": bad}))
    assert prefs.load_sheet_keys2(p, "S") is None


def test_no_path_has_no_sheet_memory():
    prefs.save_sheet_keys2("", "S", 0, (0, 1), ("A", "B"))
    assert prefs.load_sheet_keys2("", "S") is None and prefs.load_sheet_keys2(None, "S") is None
