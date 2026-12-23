# -*- coding: utf-8 -*-
"""행·열 짝짓기 — 순번 키 · 병합한 머리글 · 머리글 없는 파일 · 겹치는 키 · 대소문자만 다른 키(v239).

모두 합성 데이터다. 앞쪽은 엔진, 뒤쪽은 실제 화면·워커·파일 경로로 돈다(화면 없이).
"""
import random
import time

import openpyxl
import pytest
from PyQt5.QtWidgets import QApplication

from excelmerge.constants import DIR_A2B, DIR_B2A, STATUS_SAME
from excelmerge.diff3_engine import (compute_diff3, count_dropped3, match_columns3, renumbered_keys,
                                     unnamed_tail_differs)
from excelmerge.diff_engine import (column_doubt, compute_diff, count_dropped_key_rows, match_columns,
                                    usable_col_meta)
from excelmerge.loaders import clear_values_cache, load_values_any


def _diff(a, b, key_col=0, key_row=0):
    cm = match_columns(a, b, key_row)
    by: set = set()
    m, meta = compute_diff(a, b, key_col, key_row, usable_col_meta(cm, key_col), by)
    changed = {(r, c): (x[1], x[2]) for r, row in enumerate(m) for c, x in enumerate(row)
               if x[0] != STATUS_SAME}
    return changed, meta, by


# ── keys-4: 겹치거나 빈 키 ────────────────────────────────────────────────────

SALES = [["Date", "Store", "Item", "Qty"],
         ["2024-01-01", "North", "Pen", "1"], ["2024-01-01", "South", "Pen", "2"],
         ["2024-01-02", "North", "Cup", "3"], ["2024-01-02", "South", "Cup", "4"],
         ["", "", "Total", "10"]]


def _edit(rows, **cells):
    out = [list(r) for r in rows]
    for k, v in cells.items():
        r, c = map(int, k[1:].split("_"))
        out[r][c] = v
    return out


def test_repeated_and_blank_key_rows_are_compared():
    b = _edit(SALES, c2_3="200", c5_3="208")
    changed, meta, by = _diff(SALES, b)
    assert changed == {(2, 3): ("2", "200"), (5, 3): ("10", "208")}
    assert meta == [(i, i) for i in range(6)]
    assert by == {1, 2, 3, 4, 5}
    assert count_dropped_key_rows(SALES, b, 0) == 6          # A 3 · B 3


def test_one_inserted_row_does_not_shift_the_rest_of_the_group():
    b = [list(r) for r in SALES]
    b.insert(2, ["2024-01-01", "East", "Ink", "7"])
    changed, meta, _by = _diff(SALES, b)
    assert {r for r, _c in changed} == {meta.index((None, 2))}
    assert [m for m in meta if None in m] == [(None, 2)]


def test_a_deleted_row_in_a_group():
    b = [r for i, r in enumerate(SALES) if i != 1]
    _changed, meta, _by = _diff(SALES, b)
    assert [m for m in meta if None in m] == [(1, None)]


def test_empty_rows_are_neither_compared_nor_counted():
    a = SALES[:3] + [["", "", "", ""]] + SALES[3:]
    _c, meta, _by = _diff(a, SALES)
    assert len(meta) == len(SALES) and not any(None in m for m in meta)
    assert count_dropped_key_rows(a, SALES, 0) == 6


def test_an_identical_blank_key_row_pairs_wherever_it_is():
    """빈 키 행을 복사하면 시트 끝에 붙는다 — 다시 비교하면 같은 행이어야 한다(저장할 때마다 또 붙지 않게)."""
    a = [["ID", "Note"], ["1", "a"], ["", "memo x"], ["2", "b"], ["3", "c"]]
    b = [["ID", "Note"], ["1", "a"], ["2", "b"], ["3", "c"], ["", "memo x"]]
    changed, meta, _by = _diff(a, b)
    assert not changed and not any(None in m for m in meta)


def test_unique_keys_give_the_same_result_as_plain_key_matching():
    """겹치거나 빈 키가 없으면 예전 규칙 그대로 — 키로 맞추고, A 순서에 B 전용 행을 제자리에 끼운다."""
    rnd = random.Random(5)
    for _ in range(60):
        ids = [f"id{i}" for i in range(rnd.randint(1, 25))]
        a_ids = [k for k in ids if rnd.random() < 0.8]
        b_ids = [k for k in ids if rnd.random() < 0.8]
        rnd.shuffle(b_ids)
        a = [["ID", "V", "W"]] + [[k, str(rnd.randint(0, 3)), "x"] for k in a_ids]
        b = [["ID", "V", "W"]] + [[k, str(rnd.randint(0, 3)), "x"] for k in b_ids]
        _c, meta, by = _diff(a, b)
        want, pending = {k: [] for k in a_ids}, []
        for k in b_ids:
            if k in want:
                want[k] += pending
                pending = []
            else:
                pending.append(k)
        order = [x for k in a_ids for x in (*want[k], k)] + pending
        at = [{k: i for i, k in enumerate(ks, 1)} for ks in (a_ids, b_ids)]
        assert meta == [(0, 0)] + [(at[0].get(k), at[1].get(k)) for k in order]
        assert not by


def test_random_tables_lose_no_row_and_invent_none():
    rnd = random.Random(9)
    for _ in range(80):
        def table():
            return [["K", "V", "W"]] + [[rnd.choice(["", "a", "A", "b", "c"]), str(rnd.randint(0, 2)),
                                         rnd.choice(["", "x", "y"])] for _ in range(rnd.randint(0, 12))]
        a, b = table(), table()
        _c, meta, _by = _diff(a, b)
        for side, data in enumerate((a, b)):
            got = [m[side] for m in meta if m[side] is not None]
            assert sorted(got) == [i for i, r in enumerate(data) if any(r)]


def test_thousands_of_rows_under_a_few_keys_stay_fast():
    rnd = random.Random(2)
    a = [["Region", "Seq", "X", "Y", "Z"]] + [
        [f"R{i % 5}", str(rnd.randint(0, 9)), str(rnd.randint(0, 9)), str(rnd.randint(0, 9)), "0"]
        for i in range(20000)]
    b = [list(r) for r in a]
    for i in range(100, 20000, 1000):
        b[i][4] = "edited"
    b.insert(9000, ["R1", "new", "new", "new", "new"])
    t = time.perf_counter()
    changed, meta, _by = _diff(a, b)
    assert time.perf_counter() - t < 15                      # 보통 1초 안팎
    assert len(meta) == 20002
    assert sum(1 for v in changed.values() if v[1] == "edited") == 20


# ── keys-5: 대소문자만 다른 키 ─────────────────────────────────────────────────

CRM = [["Id", "Name", "Phone"], ["0015g00000AbCdE", "Ann", "100"], ["0015g00000aBcDe", "Bob", "200"],
       ["Item.Foo", "Cup", "1"]]


def test_exact_keys_win_over_case_insensitive_ones():
    b = _edit(CRM, c2_2="999", c3_0="item.foo")
    changed, meta, by = _diff(CRM, b)
    assert changed == {(2, 2): ("200", "999"), (3, 0): ("Item.Foo", "item.foo")}
    assert not by and not any(None in m for m in meta)
    assert count_dropped_key_rows(CRM, b, 0) == 0


def test_exact_keys_win_in_three_files_too():
    right = _edit(CRM, c2_2="999", c3_0="item.foo")
    amb: set = set()
    m, meta = compute_diff3(CRM, CRM, right, 0, 0, None, amb)
    assert not amb and not any(None in t for t in meta)
    assert [(r, c) for r, row in enumerate(m) for c, x in enumerate(row) if x[0] != "same"] == [(2, 2), (3, 0)]
    assert count_dropped3(CRM, CRM, right, None, 0, 0) == 0


def test_a_case_variant_present_in_one_file_only_is_a_new_row():
    b = CRM + [["ITEM.FOO", "Mug", "9"]]
    _c, meta, _by = _diff(CRM, b)
    assert [m for m in meta if None in m] == [(None, 4)]


# ── keys-3: 머리글 행이 없는 파일 ──────────────────────────────────────────────

NOHEAD = [["1", "5", "3"], ["2", "10", "20"], ["3", "11", "21"], ["4", "12", "22"]]


@pytest.mark.parametrize("first", [["1", "3", "5"], ["1", "5", "4"], ["1", "3", "3"]])
def test_editing_the_first_row_of_a_headerless_file_keeps_the_columns(first):
    b = [first] + _edit(NOHEAD, c2_2="99")[1:]
    changed, _meta, _by = _diff(NOHEAD, b)
    assert {(r, c) for r, c in changed if r} == {(2, 2)}
    assert {c for r, c in changed if not r} == {c for c in range(3) if first[c] != NOHEAD[0][c]}


def test_renamed_header_is_one_changed_cell():
    a = [["ID", "Name", "Price"], ["p1", "Pen", "10"], ["p2", "Cup", "20"], ["p3", "Bag", "30"]]
    changed, _meta, _by = _diff(a, _edit(a, c0_1="Title"))
    assert changed == {(0, 1): ("Name", "Title")}


def test_moved_columns_still_follow_their_names():
    a = [["ID", "Name", "Price"], ["p1", "Pen", "10"], ["p2", "Cup", "20"], ["p3", "Bag", "30"]]
    b = [[r[0], r[2], r[1]] for r in a]
    assert match_columns(a, b, 0) == [(0, 0), (1, 2), (2, 1)]
    assert not _diff(a, b)[0]


def test_a_tie_keeps_the_names():
    """값이 똑같은 두 열을 맞바꿨다 — 어느 쪽이 맞는지 데이터로 알 수 없으면 이름을 따른다."""
    a = [["ID", "Min", "Max"]] + [[str(i), str(i * 3), str(i * 3)] for i in range(1, 9)]
    b = [["ID", "Max", "Min"]] + [list(r) for r in a[1:]]
    assert match_columns(a, b, 0) == [(0, 0), (1, 2), (2, 1)]


def test_a_replaced_column_is_not_paired_with_the_removed_one():
    a = [["ID", "Name", "Price"], ["p1", "Pen", "10"], ["p2", "Cup", "20"], ["p3", "Bag", "30"]]
    b = [["ID", "Name", "Color"], ["p1", "Pen", "red"], ["p2", "Cup", "blue"], ["p3", "Bag", "tan"]]
    assert match_columns(a, b, 0) == [(0, 0), (1, 1), (2, None), (None, 2)]


def test_an_unnamed_note_column_does_not_make_three_files_doubtful():
    """진짜 머리글 표에서 한 열을 지우고 한 열을 끼웠다 — 이름 없는 꼬리 열이 있어도 의심하지 않는다."""
    base = [["ID", "Name", "Price"]] + [[f"p{i}", f"n{i}", str(i * 7), f"note{i}"] for i in range(1, 9)]
    side = [["ID", "Color", "Name"]] + [[r[0], f"c{r[0]}", r[1], r[3]] for r in base[1:]]
    assert not column_doubt(base, side, 0)


def test_a_headerless_file_with_a_column_removed_is_doubtful():
    """첫 행에 같은 값이 여럿인 머리글 없는 파일에서 열을 지우면 'n번째 같은 이름' 이 옆 열로 밀린다."""
    base = [["s0", "1", "20.5", "1", "0"]] + [[f"s{i}", str(i % 4), f"{20 + i}.5", str(i % 7), "0"]
                                              for i in range(1, 20)]
    removed = [[r[0], *r[2:]] for r in base]
    assert (1, 2) in match_columns(base, removed, 0, unnamed_tail=False)           # 지운 열이 다른 열과 짝지어졌다
    assert column_doubt(base, removed, 0)
    header = [["ID", "Temp", "Time", "Flag"]] + [[f"s{i}", str(i % 4), str(i * 9), "0"] for i in range(1, 20)]
    for side in ([[r[0], *r[2:]] for r in header], [[r[0], "x", *r[1:]] for r in header]):
        assert not column_doubt(header, side, 0)                                    # 진짜 머리글이면 의심하지 않는다


# ── keys-2: 병합한 머리글 ─────────────────────────────────────────────────────

MERGED = [["Product", "2024", "", "2025", ""], ["", "Q1", "Q2", "Q1", "Q2"],
          ["Pen", "1", "2", "3", "4"], ["Cup", "5", "6", "7", "8"]]


def test_a_column_inserted_before_merged_headers_does_not_shift_the_rest():
    b = [[r[0], x, *r[1:]] for r, x in zip(_edit(MERGED, c3_2="66"), ["Code", "", "P1", "C1"])]
    assert match_columns(MERGED, b, 0) == [(0, 0), (None, 1), (1, 2), (2, 3), (3, 4), (4, 5)]
    changed, _meta, _by = _diff(MERGED, b)
    assert {v for (r, c), v in changed.items() if c != 1} == {("6", "66")}


def test_merged_headers_of_the_same_width_stay_positional():
    b = _edit(MERGED, c0_2="Note")
    assert match_columns(MERGED, b, 0) is None
    assert match_columns(MERGED, [r + ["x"] for r in MERGED], 0) is None        # 끝에만 붙었다 — 밀린 열이 없다


PRICES = [["Monthly price list"], ["SKU", "Name", "Price"], ["S1", "Pen", "10"], ["S2", "Cup", "20"]]


def test_a_different_unnamed_tail_is_a_risk():
    wide = [PRICES[0]] + [[r[0], x, *r[1:]] for r, x in zip(PRICES[1:], ["Region", "EU", "US"])]
    assert unnamed_tail_differs(PRICES, wide, 0)                                 # 열 수가 다르다
    swapped = [PRICES[0], ["SKU", "Price", "Name"], ["S1", "10", "Pen"], ["S2", "20", "Cup"]]
    assert unnamed_tail_differs(PRICES, swapped, 0)                              # 머리글일 수 있는 행이 다르다
    assert not unnamed_tail_differs(PRICES, _edit(PRICES, c3_2="25"), 0)
    assert not unnamed_tail_differs(PRICES, PRICES + [["S3", "Bag", "30"]], 0)
    assert not unnamed_tail_differs(PRICES, wide, 1)                             # 키 행이 진짜 머리글이면 꼬리가 없다


def test_editing_a_cell_of_an_unnamed_note_column_is_not_a_risk():
    """머리글에 이름이 없는 메모 열이 하나 있는 보통 표 — 첫 메모만 고쳤다고 자동 병합을 끄지 않는다."""
    table = [["ID", "Name", "Price"]] + [[f"p{i}", f"n{i}", str(i * 3), f"memo {i}", "chk"] for i in range(1, 6)]
    assert not unnamed_tail_differs(table, _edit(table, c1_3="new memo"), 0)
    assert not unnamed_tail_differs(PRICES, _edit(PRICES, c1_2="Unit price"), 0)     # 제목 줄 아래 머리글의 이름만
    replaced = [PRICES[0], ["SKU", "Name", "Stock"], ["S1", "Pen", "7"], ["S2", "Cup", "8"]]
    assert unnamed_tail_differs(PRICES, replaced, 0)                               # 열을 바꿔 넣었다


# ── keys-1: 다시 매긴 순번 키 ─────────────────────────────────────────────────

TASKS = [["No", "Task", "Owner", "Status"], ["1", "Plan", "Ann", "Open"], ["2", "Build", "Bob", "Open"],
         ["3", "Test", "Cid", "Open"], ["4", "Ship", "Dee", "Open"]]


def _renumber(rows):
    return [rows[0]] + [[str(i), *r[1:]] for i, r in enumerate(rows[1:], 1)]


def _risk(base, side):
    return renumbered_keys(base, side, 0, match_columns3(side, base, base, 0), 0, 0)


def test_a_renumbered_list_is_a_risk():
    assert _risk(TASKS, _renumber(TASKS[:2] + [["", "Design", "Eve", "Open"]] + TASKS[2:]))
    assert _risk(TASKS, _renumber(TASKS[:2] + TASKS[3:]))                        # 행을 지우고 다시 매겼다


@pytest.mark.parametrize("side", [
    TASKS[:4] + [["", "Design", "Eve", "Open"]] + TASKS[4:],                       # 마지막 행 바로 앞에 끼웠다
    TASKS[:3] + [["", "Design", "Eve", "Open"], ["", "Draw", "Fay", "Open"]] + TASKS[3:],
    TASKS[:3] + TASKS[4:],                                                        # 마지막에서 둘째 행을 지웠다
], ids=["insert-one", "insert-two", "delete-one"])
def test_a_list_renumbered_near_its_end_is_a_risk(side):
    """마지막 한두 행만 밀려도 다른 쪽이 그 행을 고치면 끼운 행에 저장된다."""
    assert _risk(TASKS, _renumber(side))


def test_copying_the_last_record_and_editing_the_original_is_not_renumbering():
    last = TASKS[4]
    assert not _risk(TASKS, _edit(TASKS, c4_2="Zoe") + [["5", *last[1:]]])
    assert not _risk(TASKS, TASKS[:4] + [["4", "Pack", "Hal", "Open"], ["5", "Send", "Ida", "Open"]])
    assert not _risk(TASKS, TASKS[:3] + [["3", *last[1:]], ["4", *TASKS[3][1:]]])


def test_a_real_id_table_is_not_a_renumbered_list():
    assert not _risk(TASKS, TASKS)
    assert not _risk(TASKS, TASKS + [["5", "Sell", "Fay", "Open"], ["6", "Rest", "Gil", "Open"]])
    swapped = [TASKS[0], TASKS[1], ["2", *TASKS[3][1:]], ["3", *TASKS[2][1:]], TASKS[4]]
    assert not _risk(TASKS, swapped)
    assert not _risk(TASKS, [[r[0], r[1], r[2], "Done"] if i else r for i, r in enumerate(TASKS)])
    ids = [TASKS[0]] + [[f"T-{r[0]}", *r[1:]] for r in TASKS[1:]]
    assert not _risk(ids, [ids[0], ids[1], ["T-9", "Design", "Eve", "Open"], *ids[2:]])


# ── 실제 화면 ────────────────────────────────────────────────────────────────

def _xlsx(path, rows, **more):
    wb = openpyxl.Workbook()
    wb.active.title = "S1"
    for name, data in {"S1": rows, **more}.items():
        ws = wb[name] if name in wb.sheetnames else wb.create_sheet(name)
        for r in data:
            ws.append([v if v != "" else None for v in r])
    wb.save(str(path))
    return str(path)


def _wait(pred, timeout=25.0):
    app = QApplication.instance()
    end = time.time() + timeout
    while time.time() < end:
        app.processEvents()
        if pred():
            return True
        time.sleep(0.01)
    return bool(pred())


def _rows(path, sheet=None):
    clear_values_cache()
    data = [list(r) for r in load_values_any(path, sheet_name=sheet)] if sheet else [list(r) for r in load_values_any(path)]
    for r in data:
        while r and r[-1] == "":
            r.pop()
    while data and not data[-1]:
        data.pop()
    return data


def _trim(rows):
    out = [list(r) for r in rows]
    for r in out:
        while r and r[-1] == "":
            r.pop()
    return out


@pytest.fixture
def win(qapp, monkeypatch):
    from excelmerge import diff3_view, diff_view
    from excelmerge.main_window import MainWindow
    told = []
    for mod in (diff_view, diff3_view):
        monkeypatch.setattr(mod.QMessageBox, "information", staticmethod(lambda *a, **k: told.append(a[2])))
    w = MainWindow()
    w.told = told
    w.show()
    yield w
    w.close()
    w.deleteLater()
    qapp.processEvents()


def _done(view):
    if not hasattr(view, "_diff_matrix"):
        return view.status.currentMessage().startswith("비교 완료")
    return bool(view._diff_matrix) and view.status.currentMessage().startswith("비교 완료")


def _open(win, a, b):
    view = win.open_file_compare(a, b)
    assert _wait(lambda: _done(view)), view.status.currentMessage()
    return view


def _stage(view, cells, direction):
    """화면에서 칸을 고르고 우클릭 → 병합 준비 한 것과 같은 길."""
    tables = view.panel_a.table, view.panel_b.table
    keep = [t.get_selected_cells for t in tables]
    tables[0].get_selected_cells, tables[1].get_selected_cells = (lambda: set(cells)), set
    try:
        view._stage_selected(direction)
    finally:
        for t, _f in zip(tables, keep):
            del t.get_selected_cells


def _save(view, side):
    view._set_save_btn_state()
    view._save_staged(side)
    assert _wait(lambda: not view._saving_now() and view._post_save_carry is None
                 and view.status.currentMessage().startswith(("비교 완료", "저장 완료"))), \
        view.status.currentMessage()


def _at(view, a_row=None, b_row=None):
    return next(r for r, m in enumerate(view._diff_row_meta)
                if (a_row is None or m[0] == a_row) and (b_row is None or m[1] == b_row))


def test_a_repeated_key_row_is_merged_into_its_own_row(win, tmp_path):
    a, b = _xlsx(tmp_path / "a.xlsx", SALES), _xlsx(tmp_path / "b.xlsx", _edit(SALES, c2_3="200", c5_3="208"))
    view = _open(win, a, b)
    msg = view.status.currentMessage()
    assert "변경된 셀: 2개" in msg and "6개는 내용 기준으로 비교함" in msg, msg
    _stage(view, {(2, 3)}, DIR_A2B)
    _stage(view, {(5, 3)}, DIR_B2A)
    _save(view, "b")
    assert _rows(b) == _trim(_edit(SALES, c5_3="208"))
    assert view._staged == {(5, 3): DIR_B2A} and view._merged_cells == {(2, 3)}
    _save(view, "a")
    assert _rows(a) == _rows(b) == _trim(_edit(SALES, c5_3="208"))


def test_deleting_one_of_the_same_key_rows_keeps_the_other_decisions(win, tmp_path):
    extra = SALES[:2] + [["2024-01-01", "East", "Ink", "7"]] + _edit(SALES, c2_3="200", c4_3="400")[2:]
    a, b = _xlsx(tmp_path / "a.xlsx", SALES), _xlsx(tmp_path / "b.xlsx", extra)
    view = _open(win, a, b)
    _stage(view, {(_at(view, b_row=2), 1)}, DIR_A2B)              # B 의 새 행을 지운다
    _stage(view, {(_at(view, a_row=2), 3), (_at(view, a_row=4), 3)}, DIR_B2A)
    _save(view, "b")
    assert _rows(b) == _trim(_edit(SALES, c2_3="200", c4_3="400"))
    assert view._staged == {(_at(view, a_row=2), 3): DIR_B2A, (_at(view, a_row=4), 3): DIR_B2A}
    _save(view, "a")
    assert _rows(a) == _rows(b)


def test_a_decision_that_cannot_be_told_apart_is_released(win, tmp_path):
    """내용까지 똑같은 두 행은 저장 뒤 어느 것인지 알 수 없다 — 다른 행에 붙이지 않고 풀고 알린다."""
    twin = ["", "memo", "x"]
    a = _xlsx(tmp_path / "a.xlsx", [["ID", "T", "V"], ["1", "a", "1"], ["2", "b", "2"]])
    b = _xlsx(tmp_path / "b.xlsx", [["ID", "T", "V"], ["1", "a", "9"], twin, twin, ["2", "b", "2"]])
    view = _open(win, a, b)
    _stage(view, {(_at(view, b_row=2), 1)}, DIR_B2A)
    _stage(view, {(1, 2)}, DIR_A2B)
    _save(view, "b")
    assert not view._staged
    assert "대상을 찾을 수 없는 병합 준비 2개 해제됨" in view.status.currentMessage(), view.status.currentMessage()


def test_a_copied_blank_key_row_is_the_same_row_afterwards(win, tmp_path):
    rows = [["ID", "Note"], ["1", "a"], ["", "memo x"], ["2", "b"], ["3", "c"]]
    a, b = _xlsx(tmp_path / "a.xlsx", rows), _xlsx(tmp_path / "b.xlsx", rows[:2] + rows[3:])
    view = _open(win, a, b)
    _stage(view, {(_at(view, a_row=2), 1)}, DIR_A2B)
    _save(view, "b")
    assert _rows(b) == [["ID", "Note"], ["1", "a"], ["2", "b"], ["3", "c"], ["", "memo x"]]
    assert "변경된 셀: 0개" in view.status.currentMessage(), view.status.currentMessage()


def test_decisions_on_another_sheet_come_back_to_the_same_rows(win, tmp_path):
    a = _xlsx(tmp_path / "a.xlsx", SALES, S2=[["ID", "V"], ["1", "x"]])
    b = _xlsx(tmp_path / "b.xlsx", _edit(SALES, c1_3="100", c2_3="200", c5_3="208"), S2=[["ID", "V"], ["1", "y"]])
    view = _open(win, a, b)
    _stage(view, {(1, 3)}, DIR_A2B)
    _stage(view, {(2, 3), (5, 3)}, DIR_B2A)
    view.sheet_tabs.setCurrentIndex(view._sheet_names.index("S2"))
    assert _wait(lambda: view._current_sheet == "S2" and _done(view))
    _stage(view, {(1, 1)}, DIR_A2B)
    _save(view, "b")
    view.sheet_tabs.setCurrentIndex(view._sheet_names.index("S1"))
    assert _wait(lambda: view._current_sheet == "S1" and _done(view))
    assert view._staged == {(2, 3): DIR_B2A, (5, 3): DIR_B2A}
    assert view._merged_cells == {(1, 3)}
    assert _rows(b, "S1") == _trim(_edit(SALES, c2_3="200", c5_3="208"))


def test_undo_and_the_changes_only_filter_see_repeated_key_rows(win, tmp_path):
    a, b = _xlsx(tmp_path / "a.xlsx", SALES), _xlsx(tmp_path / "b.xlsx", _edit(SALES, c4_3="400"))
    view = _open(win, a, b)
    assert view.diff_only_btn.isChecked()
    hidden = [view.panel_a.table.isRowHidden(r) for r in range(6)]
    assert not hidden[4] and hidden[1] and hidden[2] and hidden[3]
    _stage(view, {(4, 3)}, DIR_A2B)
    view._undo()
    assert not view._staged


def test_case_variant_records_are_found_again_after_a_save(win, tmp_path):
    a, b = _xlsx(tmp_path / "a.xlsx", CRM), _xlsx(tmp_path / "b.xlsx", _edit(CRM, c1_2="111", c2_2="999", c3_0="item.foo"))
    view = _open(win, a, b)
    assert "변경된 셀: 3개" in view.status.currentMessage() and "⚠" not in view.status.currentMessage()
    _stage(view, {(1, 2)}, DIR_A2B)
    _stage(view, {(2, 2), (3, 0)}, DIR_B2A)
    _save(view, "b")
    assert view._staged == {(2, 2): DIR_B2A, (3, 0): DIR_B2A}
    _save(view, "a")
    assert _rows(a) == _rows(b) == _edit(CRM, c2_2="999", c3_0="item.foo")


# ── 3파일: 자동 병합 ──────────────────────────────────────────────────────────

def _open3(win, tmp_path, left, base, right):
    paths = [_xlsx(tmp_path / f"{n}.xlsx", d) for n, d in (("left", left), ("base", base), ("right", right))]
    view = win.open_merge3(*paths)
    assert _wait(lambda: _done(view)), view.status.currentMessage()
    return view, paths[1]


@pytest.mark.parametrize("left, base, right, reason, what", [
    (_renumber(TASKS[:2] + [["", "Design", "Eve", "Open"]] + TASKS[2:]), TASKS, _edit(TASKS, c3_3="Done"),
     "키 열의 번호가 다시 매겨져 같은 번호가 서로 다른 행을 가리킵니다", "행이 잘못 연결될 수 있어"),
    # 제목 줄 아래가 머리글 없이 바로 데이터다(머리글이 있으면 그 행으로 맞춘다 — test_v240_head)
    ([PRICES[0]] + [[r[0], x, *r[1:]] for r, x in zip(PRICES[2:], ["EU", "US"])], [PRICES[0], *PRICES[2:]],
     _edit([PRICES[0], *PRICES[2:]], c2_2="25"), "머리글에 이름이 없는 열의 구성이 파일마다 다릅니다", "열이 잘못 연결될 수 있어"),
], ids=["renumbered", "unnamed-tail"])
def test_auto_merge_is_off_when_rows_or_columns_may_be_misaligned(win, tmp_path, left, base, right, reason, what):
    view, path = _open3(win, tmp_path, left, base, right)
    assert f"{reason}(자동 병합 제외)" in view.status.currentMessage()
    view._auto_merge()
    assert not view._staged
    assert win.told and win.told[-1].startswith(f"{reason}. {what} 자동 병합을 실행하지 않습니다.")
    assert _rows(path) == base


@pytest.mark.parametrize("base0, left0", [
    (["1", "5", "3", "8"], ["1", "3", "3", "8"]),       # 고친 값이 옆 열의 이름과 같다
    (["1", "0", "0", "5"], ["1", "7", "0", "5"]),       # 이름이 겹치는 열
], ids=["same-as-a-neighbour", "repeated-names"])
def test_headerless_first_row_edit_merges_into_the_right_column(win, tmp_path, base0, left0):
    body = [["2", "10", "20", "30"], ["3", "11", "21", "31"], ["4", "12", "22", "32"]]
    view, path = _open3(win, tmp_path, [left0] + body, [base0] + body, [base0] + _edit(body, c2_3="99"))
    assert "자동 병합 제외" not in view.status.currentMessage()
    view._auto_merge()
    assert len(view._staged) == 2
    view._save()
    assert _wait(lambda: _rows(path) == [left0] + _edit(body, c2_3="99")), _rows(path)


def test_columns_the_data_contradicts_but_cannot_settle_are_a_risk():
    """일부 열만 자리가 맞는다 — 위치로도 이름으로도 확실하지 않으면 자동 병합에 맡기지 않는다."""
    base = [["1", "a", "b", "c"]] + [[str(i), f"x{i}", f"y{i}", f"z{i}"] for i in range(2, 14)]
    side = [["1", "b", "a", "q"]] + [[r[0], r[1], f"new{r[0]}", r[3]] for r in base[1:]]
    assert column_doubt(base, side, 0)


def test_an_edit_does_not_land_on_a_row_inserted_before_the_last_one(win, tmp_path):
    left = _renumber(TASKS[:4] + [["", "Design", "Eve", "Open"]] + TASKS[4:])
    view, path = _open3(win, tmp_path, left, TASKS, _edit(TASKS, c4_3="Done"))
    assert "자동 병합 제외" in view.status.currentMessage()
    view._auto_merge()
    assert not view._staged and _rows(path) == TASKS


def test_auto_merge_stays_on_for_an_ordinary_id_table(win, tmp_path):
    left = TASKS + [["5", "Sell", "Fay", "Open"], ["6", "Rest", "Gil", "Open"]]
    view, _path = _open3(win, tmp_path, left, TASKS, _edit(TASKS, c3_3="Done"))
    assert "자동 병합 제외" not in view.status.currentMessage()
    view._auto_merge()
    assert view._staged
