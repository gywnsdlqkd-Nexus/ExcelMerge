# -*- coding: utf-8 -*-
"""제목 줄 아래에 있는 머리글 행을 찾아 키 행으로 쓴다(v240, header_row).

표 위에 제목 · 작성일 · 빈 줄이 있으면 열이 위치로 짝지어져, 한쪽이 열 하나를 끼운 파일을 병합할 때 그 오른쪽
값이 다른 머리글 아래에 저장됐다. 앞쪽은 엔진, 뒤쪽은 실제 화면 · 워커 · 파일 경로로 돈다. 모두 합성 데이터다.
"""
import os
import time

import openpyxl
import pytest
from PyQt5.QtWidgets import QApplication

from excelmerge.constants import DIR_A2B, DIR_B2A
from excelmerge.diff3_engine import match_columns3
from excelmerge.diff_engine import match_columns
from excelmerge.loaders import clear_values_cache, load_values_any


def _key(a, b):
    from excelmerge.header_row import auto_key
    return auto_key(a, b)


def _key3(*datas):
    from excelmerge.header_row import auto_key3
    return auto_key3(*datas)


def _with_col(rows, at, name, values, header):
    """header 행부터 at 열 자리에 새 열을 끼운 표(제목 줄은 그대로)."""
    values = iter(values)
    return [list(r) if i < header or not any(r) else [*r[:at], name if i == header else next(values), *r[at:]]
            for i, r in enumerate(rows)]


def _named(rows, header, a, b, pairs):
    return {(a[header][x], b[header][y]) for x, y in pairs if None not in (x, y) and a[header][x]}


ORDERS = [["Order", "Customer", "Qty", "Amount"], ["1001", "Kim", "3", "1200"], ["1002", "Sato", "1", "800"],
          ["1003", "Weber", "7", "4100"], ["1004", "Silva", "2", "950"], ["1005", "Nowak", "5", "2300"]]
STAFF = [["社員番号", "氏名", "部署", "入社日"], ["E01", "佐藤", "営業", "2020-04-01"], ["E02", "鈴木", "開発", "2021-04-01"],
         ["E03", "高橋", "総務", "2019-10-01"], ["E04", "田中", "開発", "2022-04-01"]]
LABEL = [["Wort", "Übersetzung", "Bereich"], ["Haus", "house", "Bau"], ["Baum", "tree", "Natur"],
         ["Fluss", "river", "Natur"], ["Brücke", "bridge", "Bau"]]


def _pad(rows, n=1):
    return [[*[""] * n, *r] if any(r) else list(r) for r in rows]


# ── 머리글 행 찾기 ───────────────────────────────────────────────────────────

@pytest.mark.parametrize("above, table, key", [
    ([["Sales Report"], ["2026-01-05"], []], ORDERS, (3, 0)),
    ([["人事一覧"]], STAFF, (1, 0)),
    ([["Glossar"], []], LABEL, (2, 0)),                                        # 아래가 모두 글자여도 이름이 다 같다
    ([[], []], ORDERS, (2, 0)),                                                # 빈 줄뿐
    ([["", "주문 현황"], []], _pad(ORDERS), (2, 1)),                            # B열에서 시작하는 표
    ([["", "", "Report"], []], _pad(ORDERS, 2), (2, 2)),                       # C열
    ([["Report"], ["Author", "Kim"], ["Dept", "Sales"], []], ORDERS, (4, 0)),  # 작성 정보 두 칸
    ([["Budget"], []], [["Item", "2024", "2025", "2026"], ["Rent", "10", "11", "12"], ["Power", "3", "4", "4"],
                        ["Water", "1", "1", "2"]], (2, 0)),                    # 연도 머리글
], ids=["title", "japanese", "all-text", "blank", "column-b", "column-c", "author", "years"])
def test_the_header_below_the_title_becomes_the_key_row(above, table, key):
    a = above + table
    h = len(above)
    b = _with_col(a, key[1] + 1, "New", [f"n{i}" for i in range(20)], h)
    for x, y in ((a, a), (a, b), (b, a)):
        row, col, pairs = _key(x, y)
        assert (row, col) == key
        assert all(m == n for m, n in _named(a, h, x, y, pairs or [(c, c) for c in range(len(a[h]))]))
    pairs = _key(a, b)[2]
    assert len(_named(a, h, a, b, pairs)) == len([v for v in a[h] if v]) and (None, key[1] + 1) in pairs
    assert _key3(b, a, a) == key


@pytest.mark.parametrize("rows", [
    ORDERS,
    [["ID", "Name", "Power"], ["int", "string", "int"], ["key", "표시 이름", "공격력"], ["1", "A", "10"], ["2", "B", "20"]],
    [["ID", "Name"], [], ["Code", "Label", "Size"], ["1", "A", "10"], ["2", "B", "20"]],
    ORDERS[1:],                                                               # 머리글이 없다
    [["1", "0", "0", "5"], ["2", "0", "1", "5"], ["3", "1", "0", "7"]],
    [["Memo"], [], ["1001", "Kim", "3"], ["1002", "Sato", "1"]],               # 제목 아래가 바로 데이터
    [["Request form"], ["Name", "Kim"], ["Dept", "Sales"], ["Date", "2026-01-02"], ["Reason", "Travel"]],
    [["Notes"], ["This sheet lists every order"], ["Please ask the owner before editing"]],
    [["Title"]], [["Title"], ["a", "b"]], [[""]],
    [["Report"], ["Seoul", "Ann", "Ann"], ["Tokyo", "Bob", "Ann"], ["Paris", "Ann", "Bob"]],   # 값이 되풀이된다
    [["North", "", "", "South"], ["ID", "Qty", "", "ID"], ["1", "5", "", "9"], ["2", "6", "", "8"]],  # 나란한 두 표
], ids=["row1", "type-rows", "second-table", "headerless", "numbers", "title-then-data", "form", "notes", "one-cell",
        "two-rows", "empty", "repeated", "side-by-side"])
def test_anything_uncertain_stays_on_row_1(rows):
    edited = [list(r) for r in rows]
    edited[-1][-1] = "x9"
    for b in (rows, edited):
        assert _key(rows, b) == (0, 0, match_columns(rows, b, 0))
        assert _key3(b, rows, rows) == (0, 0)


def test_different_headers_or_missing_files_stay_on_row_1():
    title = [["Report"], []]
    assert _key(title + ORDERS, title + STAFF)[:2] == (0, 0)
    assert _key(title + ORDERS, ORDERS[1:])[:2] == (0, 0)
    assert _key(title + ORDERS, [])[:2] == (0, 0)
    assert _key3(title + ORDERS, [], title + ORDERS) == (0, 0)
    assert _key3([], title + ORDERS, title + ORDERS) == (2, 0)                  # 이 시트가 없는 파일은 빼고 본다


def test_a_different_number_of_title_lines_still_matches_by_name():
    a = [["Report"], []] + ORDERS
    b = [["Report"], ["Rev. 2"], []] + _with_col(ORDERS, 2, "Region", ["EU", "AS", "EU", "SA", "EU"], 0)
    row, col, pairs = _key(a, b)
    assert (row, col) == (0, 0)                 # 키 행은 하나뿐이라 옮기지 못한다
    assert pairs == [(0, 0), (1, 1), (None, 2), (2, 3), (3, 4)]


def test_two_line_headers_keep_each_group_together():
    a = [["Report"], [], ["", "2025", "", "2026", ""], ["Item", "Qty", "Cost", "Qty", "Cost"],
         ["Pen", "1", "10", "2", "11"], ["Cup", "3", "12", "4", "13"], ["Ink", "5", "14", "6", "15"]]
    b = [r if i < 2 else [*r[:1], x, *r[1:]] for i, (r, x) in enumerate(zip(a, ["", "", "", "Unit", "ea", "ea", "ml"]))]
    row, col, pairs = _key(a, b)
    assert (row, col) == (3, 0)
    assert [p for p in pairs if p[0] is not None] == [(0, 0), (1, 2), (2, 3), (3, 4), (4, 5)]
    assert _key3(b, a, a) == (3, 0)
    assert [t[:2] for t in match_columns3(b, a, a, 3) if t[1] is not None] == [(0, 0), (2, 1), (3, 2), (4, 3), (5, 4)]


# ── 검토에서 찾은 표 ─────────────────────────────────────────────────────────

LEGEND = [["Übersicht"], ["rot", "gesperrt"], ["grün", "fertig"], ["blau", "neu"], []]


def test_a_list_above_a_second_table_is_still_matched_by_key():
    """한 열짜리 목록 아래에 다른 표가 있다 — 그 표의 머리글을 키 행으로 쓰면 목록의 행이 자리끼리 맞춰졌다."""
    below = [[], ["Table 2"], ["Code", "Label", "Factor"], ["1", "a", "0.5"], ["2", "b", "0.7"], ["3", "c", "0.9"]]
    parts = [["P-72016"], ["P-9492"], ["P-54647"], ["P-90919"], ["P-1254"]]
    a, b = parts + below, [parts[0], ["P-11111"], *parts[1:4]] + below
    assert _key(a, b)[:2] == (0, 0) and _key3(b, a, a) == (0, 0)
    assert _key(a, a[:4] + [["P-1255"]] + a[5:])[0] == 7                         # 행이 밀리지 않으면 찾는다


def test_a_wide_table_without_a_header_is_not_taken_for_title_lines():
    a = [["Stock"], ["1", "Seoul", "x", "4", "K1"], ["2", "Busan", "y", "5", "K2"], ["3", "Jeju", "z", "6", "K3"], [],
         ["Table 2"], ["Code", "Label", "Factor"], ["1", "a", "0.5"], ["2", "b", "0.7"]]
    assert _key(a, a)[:2] == (0, 0)


def test_a_legend_between_the_title_and_the_table_is_not_the_header():
    table = [["Nr.", "Menge"]] + [[str(i), str(i * 7 % 11)] for i in range(1, 25)]
    assert _key(LEGEND + table, LEGEND + table)[0] == 5
    assert _key(LEGEND + table[1:], LEGEND + table[1:])[0] == 0


def test_the_first_row_below_a_header_with_a_side_block_is_not_the_header():
    """머리글 오른쪽에 번호 매긴 값 목록이 붙어 머리글로 정하지 못하는 표 — 그다음 행을 머리글로 골랐다."""
    a = [["", "Item level"], [], ["", "Name", "Info", "Desc", "Type", "Range", "", "1", "ItemType"],
         ["", "UniqueID", "Serial", "", "", "", "", "No.", "List", "Note"],
         ["", "ItemType", "Kind", "Kind of item (1 = blade)", "int", "0~9", "", "101", "Blade", "-"],
         ["", "Level", "Step", "Step of the item", "int", "0~5", "", "102", "Shield", "-"]]
    assert _key(a, a)[0] == 0


def test_a_named_column_is_not_matched_by_content_with_an_unnamed_one():
    """1행이 머리글이고 아래의 다른 표가 이름 없는 열까지 쓴다 — 삭제된 열이 그 이름 없는 열과 짝지어졌다."""
    small = [["Code", "Date"]] + [[f"P-{i * 37}", f"2026-01-{i + 1:02d}"] for i in range(20)]
    wide = [[r[0], x, r[1], y] for r, x, y in zip(small, ["Unit", *["USD"] * 20], ["Owner", *["Kim", "Lee", "Kim", "Oh"] * 5])]
    below = [[], ["T2"], ["Key", "Label", "Factor"], ["a", "x", "0.5"], ["b", "y", "0.7"], ["c", "z", "0.9"]]
    a, b = wide + below, small + below
    named = [(0, 0), (1, None), (2, 1), (3, None)]
    assert match_columns(a, b, 0)[:4] == named and _key(a, b) == (0, 0, match_columns(a, b, 0))


def test_a_renamed_column_among_namesakes_keeps_its_place():
    """두 줄 머리글에서 열 하나의 이름만 바꾸면 '2번째 같은 이름' 이 옆 묶음의 열로 밀렸다."""
    a = [["売上"], [], ["", "2025", "", "2026", "", "2027"], ["品目", "数量", "区分", "数量", "区分", "数量"]]
    a += [[f"品{i}", "0", "A", str(i * 3 + 20), str(i * 250 + 11), "0"] for i in range(8)]
    b = [list(r) for r in a]
    b[3][1] = "個数"
    b[5][1] = b[9][1] = "4"
    for x, y in ((a, b), (b, a)):
        row, col, pairs = _key(x, y)
        assert (row, col) == (3, 0) and all(m == n for m, n in pairs)
        assert all(m == n for m, n in _key(x[:5], y[:5])[2])                     # 확인할 행이 하나뿐이어도 같다


@pytest.mark.parametrize("above", [[["", "Orders"], []], [["", "Orders"], ["", "Author", "Kim", "Date", "2026-01-02", "Rev", "3"], []]],
                         ids=["title", "wide-author-line"])
def test_a_table_at_column_b_is_matched_by_name_even_with_the_same_width(above):
    """B열에서 시작하는 표 — 한 열을 넣고 다른 열을 지워 폭이 같거나 작성자 줄이 표보다 넓으면 위치로 맞춰졌다."""
    h = len(above)
    table = [[*r, x] for r, x in zip(ORDERS, ["Memo", "a", "b", "c", "d", "e"])]
    a = above + _pad(table)
    b = above + _pad([[r[0], x, *r[1:4]] for r, x in zip(table, ["Region", "EU", "AS", "EU", "SA", "EU"])])
    row, col, pairs = _key(a, b)
    assert (row, col) == (h, 1)
    want = {(n, n) for n in ORDERS[0]}
    named = [t for t in pairs if None not in t and max(t) < 6]
    assert _named(a, h, a, b, named) >= want and all(a[h][x] == b[h][y] for x, y in named)
    assert match_columns(a, b, h) == pairs                                       # 사용자가 고른 키 행도 같다
    used = {c for r in a for c, v in enumerate(r) if v}
    assert used <= {x for x, _y in pairs} and len(pairs) == len(set(pairs)), "제목 줄에만 값이 있는 열도 비교에 남는다"
    renamed = [list(r) for r in a]
    renamed[h][3] = "Pieces"
    assert _key(a, renamed)[2] is None                                           # 밀린 열이 없으면 위치 그대로


def test_three_files_do_not_trust_a_deleted_column_among_namesakes():
    """같은 이름의 열 가운데 하나를 지우면 남은 열이 옆 열과 짝지어져 자동 병합이 다른 열에 썼다."""
    base = [["", "Report"], ["", "", "2024", "", "2025", "", "2026"], ["", "ID", "Qty", "Cost", "Qty", "Cost", "Qty"]]
    base += [["", str(i), str(i * 7), str(i * 90), f"note {i}", "0", "0"] for i in range(1, 9)]
    side = [[v for c, v in enumerate(r) if c != 4] for r in base]
    assert _key3(base, base, side) == (0, 0)
    assert _key3(base, base, base) == (2, 1)


def test_a_swapped_column_below_an_equal_author_line_is_not_merged_automatically():
    from excelmerge.diff3_engine import unnamed_tail_differs
    base = [["Report"], ["Author", "Kim", "Date", "2026-01-01"], []] + ORDERS
    side = base[:3] + [[r[0], r[2], x, r[3]] for r, x in zip(ORDERS, ["Region", "EU", "AS", "EU", "SA", "EU"])]
    assert unnamed_tail_differs(base, side, 0) and not unnamed_tail_differs(base, base, 0)


# ── 머리글을 알아볼 수 없는 표 ────────────────────────────────────────────────

LIST = [["Stock list"]] + [[f"P{i}", f"Item {i}", str(i * 7 % 13), str(1000 + i * 37)] for i in range(12)]


def test_a_column_inserted_into_a_headerless_table_is_matched_by_content():
    wide = [r if i == 0 else [*r[:2], f"loc{i}", *r[2:]] for i, r in enumerate(LIST)]
    assert match_columns(LIST, wide, 0) == [(0, 0), (1, 1), (None, 2), (2, 3), (3, 4)]
    assert match_columns(wide, LIST, 0) == [(0, 0), (1, 1), (2, None), (3, 2), (4, 3)]


def test_an_ambiguous_insertion_stays_positional():
    """끼운 자리를 정할 수 없으면(빈 열 옆) · 행이 적으면 짐작하지 않는다."""
    blank = [r if i == 0 else [r[0], "", r[2], r[3]] for i, r in enumerate(LIST)]
    wide = [r if i == 0 else [r[0], "", f"loc{i}", r[2], r[3]] for i, r in enumerate(blank)]
    assert match_columns(blank, wide, 0)[:4] == [(0, 0), (1, 1), (2, 2), (3, 3)]
    few = [r if i == 0 else [*r[:2], f"loc{i}", *r[2:]] for i, r in enumerate(LIST[:4])]
    assert match_columns(LIST[:4], few, 0)[:4] == [(0, 0), (1, 1), (2, 2), (3, 3)]


def test_a_column_added_at_the_end_is_not_moved():
    wide = [r if i == 0 else [*r, f"loc{i}"] for i, r in enumerate(LIST)]
    assert match_columns(LIST, wide, 0) == [(c, c) for c in range(5)]


# ── 실제 화면 ────────────────────────────────────────────────────────────────

def _xlsx(path, **sheets):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, rows in sheets.items():
        ws = wb.create_sheet(name)
        for r in rows:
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
    data = [list(r) for r in load_values_any(path, sheet_name=sheet)]
    for r in data:
        while r and r[-1] == "":
            r.pop()
    while data and not data[-1]:
        data.pop()
    return data


@pytest.fixture
def win(qapp, monkeypatch):
    from excelmerge import diff3_view, diff_view
    from excelmerge.main_window import MainWindow
    told = []
    for mod in (diff_view, diff3_view):
        monkeypatch.setattr(mod.QMessageBox, "information", staticmethod(lambda *a, **k: told.append(a[2])))
        monkeypatch.setattr(mod.QMessageBox, "question", staticmethod(lambda *a, **k: mod.QMessageBox.Yes))
    w = MainWindow()
    w.told = told
    w.show()
    yield w
    w.close()
    w.deleteLater()
    qapp.processEvents()


def _edit_last():
    return ORDERS[:-1] + [[*ORDERS[-1][:-1], "1"]]


def _msg(view):
    return view.status.currentMessage()


def _ready(view):
    done = _msg(view).startswith(("비교 완료", "키: "))
    return done and (not hasattr(view, "_diff_matrix") or bool(view._diff_matrix))


def _open(win, a, b):
    view = win.open_file_compare(a, b)
    assert _wait(lambda: _ready(view)), _msg(view)
    return view


def _goto(view, name):
    view.status.showMessage("")
    view.sheet_tabs.setCurrentIndex(view._sheet_names.index(name))
    assert _wait(lambda: _ready(view) or "병합 준비" in _msg(view)), _msg(view)


def _reload(view):
    view.status.showMessage("")
    view.refresh_btn.click()
    assert _wait(lambda: _ready(view)), _msg(view)


def _stage(view, cells, direction):
    tables = view.panel_a.table, view.panel_b.table
    tables[0].get_selected_cells, tables[1].get_selected_cells = (lambda: set(cells)), set
    try:
        view._stage_selected(direction)
    finally:
        for t in tables:
            del t.get_selected_cells


def _save(view, side):
    view._set_save_btn_state()
    view._save_staged(side)
    assert _wait(lambda: not view._saving_now() and view._post_save_carry is None
                 and _msg(view).startswith(("비교 완료", "저장 완료"))), _msg(view)


TITLED = [["Monthly orders"], ["2026-01-05"], []] + ORDERS
WIDE = _with_col(TITLED, 2, "Region", ["AS", "AS", "EU", "SA", "EU"], 3) + [["1006", "Rossi", "EU", "9", "7700"]]


def test_a_new_row_is_saved_under_the_right_headers(win, tmp_path):
    a, b = _xlsx(tmp_path / "a.xlsx", S=TITLED), _xlsx(tmp_path / "b.xlsx", S=WIDE)
    view = _open(win, a, b)
    assert "머리글: 4행(자동)" in _msg(view)
    assert (view._key_row, view._key_col) == (3, 0)
    r = len(view._diff_matrix) - 1
    _stage(view, {(r, 0)}, DIR_B2A)
    _save(view, "a")
    assert _rows(a)[-1] == ["1006", "Rossi", "9", "7700"]
    assert _rows(a)[:-1] == _rows(_xlsx(tmp_path / "t.xlsx", S=TITLED))
    assert "머리글: 4행(자동)" in _msg(view)


def test_decisions_survive_a_save_an_undo_and_a_sheet_switch(win, tmp_path):
    edited = [list(r) for r in TITLED]
    edited[4][3], edited[6][1] = "1300", "Weber-Lang"
    plain = [["Key", "Val"], ["k1", "1"], ["k2", "2"]]
    a = _xlsx(tmp_path / "a.xlsx", S=TITLED, P=plain)
    b = _xlsx(tmp_path / "b.xlsx", S=edited, P=[["Key", "Val"], ["k1", "1"], ["k2", "5"]])
    view = _open(win, a, b)
    _stage(view, {(4, 3)}, DIR_A2B)
    _stage(view, {(6, 1)}, DIR_A2B)
    view._undo()
    assert view._staged == {(4, 3): DIR_A2B} and view._key_row == 3
    _stage(view, {(6, 1)}, DIR_B2A)
    _goto(view, "P")
    assert view._key_row == 0 and "머리글:" not in _msg(view)
    _goto(view, "S")
    assert view._key_row == 3 and view._staged == {(4, 3): DIR_A2B, (6, 1): DIR_B2A}
    _save(view, "b")
    assert view._key_row == 3 and "머리글: 4행(자동)" in _msg(view)
    assert view._staged == {(6, 1): DIR_B2A} and view._merged_cells == {(4, 3)}
    _save(view, "a")
    assert _rows(a, "S") == _rows(b, "S") and _rows(a, "S")[4][3] == "1200" and _rows(a, "S")[6][1] == "Weber-Lang"


def test_the_users_choice_wins_and_the_automatic_one_is_not_stored(win, tmp_path):
    from excelmerge.prefs import load_sheet_key2
    a, b = _xlsx(tmp_path / "a.xlsx", S=TITLED), _xlsx(tmp_path / "b.xlsx", S=WIDE)
    view = _open(win, a, b)
    assert view._key_row == 3 and load_sheet_key2(a, "S") is None and load_sheet_key2(b, "S") is None
    view._on_key_row_changed(0)                          # 1행을 직접 고른다
    assert _wait(lambda: _ready(view) and view._key_row == 0)
    _reload(view)
    assert view._key_row == 0 and "머리글:" not in _msg(view)
    assert load_sheet_key2(a, "S")[:2] == load_sheet_key2(b, "S")[:2] == (0, 0)      # 다시 열어도 1행이다


def test_the_header_is_looked_for_again_when_the_file_changes(win, tmp_path):
    a, b = _xlsx(tmp_path / "a.xlsx", S=TITLED), _xlsx(tmp_path / "b.xlsx", S=TITLED)
    view = _open(win, a, b)
    assert view._key_row == 3
    for p in (a, b):
        _xlsx(p, S=TITLED[:1] + TITLED[2:])
    _reload(view)
    assert view._key_row == 2 and "머리글: 3행(자동)" in _msg(view)
    for p in (a, b):
        _xlsx(p, S=ORDERS)
    _reload(view)
    assert view._key_row == 0 and "머리글:" not in _msg(view)


@pytest.mark.parametrize("notes, height", [(0, 400), (14, 400), (14, 640), (14, 1000)])
def test_the_table_is_visible_below_many_title_lines(win, tmp_path, notes, height):
    """고정 행(제목 줄 ~ 머리글)이 창보다 크면 표가 빈 화면이었다 — 위쪽 제목 줄부터 접는다."""
    above = [["Survey"]] + [[f"Note {i}"] for i in range(notes)] + [[]]
    win.resize(1200, height)
    view = _open(win, _xlsx(tmp_path / "a.xlsx", S=above + ORDERS), _xlsx(tmp_path / "b.xlsx", S=above + _edit_last()))
    kr = len(above)
    assert view._key_row == kr
    view.diff_only_btn.setChecked(False)
    _wait(lambda: False, 0.3)
    t = view.panel_a.table
    fc = t._freeze
    assert fc.top.isVisible() and t.viewport().height() >= 44
    y = fc.top.rowViewportPosition(kr)
    assert 0 <= y and y + fc.top.rowHeight(kr) <= fc.top.viewport().height()       # 머리글이 다 보인다
    assert fc.corner.rowViewportPosition(kr) - fc.corner.rowViewportPosition(kr - 1) == fc.corner.rowHeight(kr - 1)
    if height == 1000:
        assert fc.top.rowAt(0) == 0                                                # 자리가 있으면 모두 보인다


def test_csv_reports_are_matched_too(win, tmp_path):
    paths = []
    for name, rows in (("a", TITLED), ("b", WIDE)):
        p = tmp_path / f"{name}.csv"
        p.write_text("\n".join(",".join(r) for r in rows) + "\n", encoding="utf-8")
        paths.append(str(p))
    view = _open(win, *paths)
    assert (view._key_row, view._raw_col_match) == (3, [(0, 0), (1, 1), (None, 2), (2, 3), (3, 4)])


# ── 3파일 ────────────────────────────────────────────────────────────────────

def _open3(win, tmp_path, left, base, right, result=False):
    paths = [_xlsx(tmp_path / f"{n}.xlsx", S=d) for n, d in (("left", left), ("base", base), ("right", right))]
    out = str(tmp_path / "result.xlsx") if result else ""
    view = win.open_merge3(*paths, result=out)
    assert _wait(lambda: _msg(view).startswith("비교 완료")), _msg(view)
    return view, out or paths[1]


@pytest.mark.parametrize("pad", [0, 1], ids=["column-a", "column-b"])
def test_three_file_auto_merge_puts_values_under_their_headers(win, tmp_path, pad):
    base = _pad(TITLED, pad) if pad else TITLED
    left = _pad(WIDE, pad) if pad else WIDE
    right = [list(r) for r in base]
    right[5][pad + 3] = "888"
    view, path = _open3(win, tmp_path, left, base, right)
    assert "머리글: 4행(자동)" in _msg(view) and "자동 병합 제외" not in _msg(view)
    assert view._key_base == pad
    view._auto_merge()
    view._save()
    want = [list(r) for r in right] + [[""] * pad + ["1006", "Rossi", "9", "7700"]]    # 새 열은 넣지 않는다(예전 규칙)
    want = _rows(_xlsx(tmp_path / "want.xlsx", S=want))
    assert _wait(lambda: not view._saving_now() and _rows(path) == want), _rows(path)


def test_the_merge_mode_result_has_the_right_columns(win, tmp_path):
    right = [list(r) for r in TITLED]
    right[5][3] = "888"
    view, out = _open3(win, tmp_path, WIDE, TITLED, right, result=True)
    assert "머리글: 4행(자동)" in _msg(view)
    assert _wait(lambda: bool(view._staged)), "P4V 병합은 처음 열 때 자동 병합을 준비한다"
    view._save()
    want = _rows(_xlsx(tmp_path / "want.xlsx", S=right + [["1006", "Rossi", "9", "7700"]]))
    assert _wait(lambda: not view._saving_now() and os.path.exists(out) and _rows(out) == want), _rows(out)


def test_columns_that_cannot_be_matched_are_not_merged_automatically(win, tmp_path):
    """빈 줄 아래가 머리글 없이 바로 데이터다 — 키 행(빈 줄)이 같아 보여 한 열씩 밀린 채 병합됐다."""
    left = [["", "", "", ""]] + [[r[0], f"x{i}", *r[1:]] for i, r in enumerate(ORDERS[1:])]
    base = [["", "", "", ""]] + ORDERS[1:]
    right = [list(r) for r in base]
    right[2][3] = "888"
    view, path = _open3(win, tmp_path, left, base, right)
    before = _rows(path)
    assert "자동 병합 제외" in _msg(view)
    view._auto_merge()
    assert not view._staged and _rows(path) == before


def test_a_three_file_choice_of_row_1_is_kept(win, tmp_path):
    view, _path = _open3(win, tmp_path, WIDE, TITLED, TITLED)
    assert view._key_row == 3
    view._on_key_row_changed(0)
    assert _wait(lambda: view._key_row == 0 and _msg(view).startswith(("비교 완료", "키: ")))
    view.status.showMessage("")
    view._on_refresh_shortcut()
    assert _wait(lambda: _msg(view).startswith("비교 완료")), _msg(view)
    assert view._key_row == 0 and "머리글:" not in _msg(view)


def test_the_last_column_with_a_value():
    """가장 넓은 행의 끝까지 찾으면 멈춘다 — 값 없는 꼬리와 길이가 다른 행이 섞여도 결과는 같아야 한다."""
    from excelmerge.diff_engine import _last_value_col
    assert _last_value_col([["Title", "", ""], ["a", "b", "c"], ["x"]], 0) == 2
    assert _last_value_col([["a", "", ""], ["", None], [], ["", "b", ""]], 0) == 1
    assert _last_value_col([["a", "b", ""], ["", "", "", "d"]], 1) == 3
    assert _last_value_col([["a", "b"]], 5) == 4 and _last_value_col([], 0) == -1
