# -*- coding: utf-8 -*-
"""2파일 열 매칭 · 키 기억 — 2026-12-21 검수 keys_columns-01 · 03 · 04 · 12.

  01  헤더 행 오른쪽 꼬리가 비어 있어도 값이 있는 열은 비교에 들어간다(1행이 제목 한 칸뿐인
      매뉴얼 시트도). 저장(병합)도 그 열의 파일 좌표에 쓴다.
  03  키 기억은 파일+시트 단위다 — 한 시트에서 고른 키가 다른 시트로 번지지 않는다.
  12  검사 제외 기억도 파일+시트 단위다.
  04  키 행을 바꾸면 열 매칭을 그 행의 이름으로 다시 맞춘다(F5 없이).
모두 합성 데이터다.
"""
import time

import openpyxl
import pytest

from excelmerge import prefs as prefs_mod
from excelmerge.diff_engine import compute_diff, match_columns, usable_col_meta
from excelmerge.prefs import (load_key_prefs, load_last_key, load_sheet_excluded2,
                              load_sheet_key2, save_last_excluded, save_last_key)


def _xlsx(path, sheets):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, rows in sheets.items():
        ws = wb.create_sheet(name)
        for r in rows:
            ws.append(r)
    wb.save(str(path))
    return str(path)


def _wait(pred, timeout=20.0):
    from PyQt5.QtWidgets import QApplication
    app = QApplication.instance()
    end = time.time() + timeout
    while time.time() < end:
        app.processEvents()
        if pred():
            return True
        time.sleep(0.01)
    return bool(pred())


def _compared(view):
    msg = view.status.currentMessage()
    return bool(view._diff_matrix) and (msg.startswith("비교 완료") or msg.startswith("키: "))


@pytest.fixture
def win(qapp, monkeypatch):
    from excelmerge import diff_view as dv
    from excelmerge.main_window import MainWindow
    monkeypatch.setattr(dv.QMessageBox, "information", staticmethod(lambda *a, **k: None))
    w = MainWindow()
    w.show()
    yield w
    w.close()
    w.deleteLater()
    qapp.processEvents()


def _open(win, a, b):
    view = win.open_file_compare(a, b)
    assert _wait(lambda: _compared(view)), view.status.currentMessage()
    return view


def _goto_sheet(view, name):
    view.sheet_tabs.setCurrentIndex(view._sheet_names.index(name))
    assert _wait(lambda: view._current_sheet == name and _compared(view)), name


def _changed_values(view):
    return {(r, c): (cell[1], cell[2]) for r, row in enumerate(view._diff_matrix)
            for c, cell in enumerate(row) if cell[0] != "same"}


# ── 01: 이름 없는 꼬리 열 ─────────────────────────────────────────────────────

def test_unnamed_tail_columns_are_compared():
    a = [["ID", "Name"], ["1", "a", "1", "x"], ["2", "b", "2", "y"]]
    b = [["ID", "Name"], ["1", "a", "9", "x"], ["2", "b", "2", "Y!"]]
    cm = match_columns(a, b, 0)
    assert cm == [(0, 0), (1, 1), (2, 2), (3, 3)], cm
    m, _meta = compute_diff(a, b, 0, 0, usable_col_meta(cm, 0))
    changed = {(r, c) for r, row in enumerate(m) for c, cell in enumerate(row) if cell[0] != "same"}
    assert changed == {(1, 2), (2, 3)}, changed


def test_title_only_first_row_shows_every_column():
    """매뉴얼 시트 — 1행은 제목 한 칸, 그 아래가 넓은 표."""
    a = [["설명서"], ["항목", "값", "비고"], ["가", "1", "메모"]]
    b = [["설명서"], ["항목", "값", "비고"], ["가", "2", "메모!"]]
    cm = match_columns(a, b, 0)
    assert cm is not None and len(cm) == 3, cm
    m, _ = compute_diff(a, b, 0, 0, usable_col_meta(cm, 0))
    assert len(m[0]) == 3
    assert sum(1 for row in m for cell in row if cell[0] != "same") == 2


def test_blank_tail_without_values_is_still_not_a_column():
    a = [["ID", "NAME", "", ""], ["k1", "x", "", ""]]
    b = [["ID", "NAME"], ["k1", "x"]]
    assert match_columns(a, b) == [(0, 0), (1, 1)]


def test_tail_follows_the_end_of_each_files_named_columns():
    """B 가 이름 있는 열을 하나 더 가졌으면 꼬리도 그만큼 뒤에서 시작한다(3파일 _unnamed_tail 규칙)."""
    a = [["ID", "V"], ["1", "a", "메모"]]
    b = [["ID", "X", "V"], ["1", "z", "a", "메모"]]
    assert match_columns(a, b) == [(0, 0), (None, 1), (1, 2), (2, 3)]


def test_three_way_matching_does_not_double_the_tail():
    from excelmerge.diff3_engine import match_columns3
    d = [["ID", "V"], ["1", "a", "m"]]
    cm = match_columns3(d, d, d, 0)
    assert cm == [(0, 0, 0), (1, 1, 1), (2, 2, 2)], cm


def test_merge_writes_the_unnamed_tail_column_to_the_right_place(tmp_path):
    """저장 좌표 — 꼬리 열의 화면 열 → 파일 열 변환(merge_build cols_of)이 맞는다."""
    from excelmerge.constants import DIR_A2B
    from excelmerge.loaders import clear_values_cache, load_values_any
    from excelmerge.workers import StagedMergeWorker
    a = _xlsx(tmp_path / "a.xlsx", {"S": [["ID", "X", "V"], [1, "x", "a", "새메모"],
                                          [2, "y", "b", "m2"]]})
    b = _xlsx(tmp_path / "b.xlsx", {"S": [["ID", "V"], [1, "a", "옛메모"], [2, "b", "m2"]]})
    clear_values_cache()
    da, db = load_values_any(a, sheet_name="S"), load_values_any(b, sheet_name="S")
    cm = usable_col_meta(match_columns(da, db, 0), 0)
    assert cm == [(0, 0), (1, None), (2, 1), (3, 2)], cm
    m, meta = compute_diff(da, db, 0, 0, cm)
    staged = {(1, 3): DIR_A2B}
    assert m[1][3][0] != "same"
    w = StagedMergeWorker(None, b, m, meta, staged, sheet_name="S", src_path=a,
                          src_sheet_name="S", col_meta=cm)
    done, err = [], []
    w.done.connect(done.append)
    w.error.connect(err.append)
    w.run()
    assert not err, err
    ws = openpyxl.load_workbook(b)["S"]
    assert [c.value for c in ws[2]] == [1, "a", "새메모"]
    assert [c.value for c in ws[3]] == [2, "b", "m2"]


def test_view_shows_the_tail_columns(win, tmp_path):
    a = _xlsx(tmp_path / "a.xlsx", {"S": [["ID", "Name"], [1, "a", 1, "x"], [2, "b", 2, "y"]]})
    b = _xlsx(tmp_path / "b.xlsx", {"S": [["ID", "Name"], [1, "a", 9, "x"], [2, "b", 2, "Y!"]]})
    view = _open(win, a, b)
    assert len(view._diff_matrix[0]) == 4
    assert view._count_changed() == 2, view.status.currentMessage()
    assert "변경된 셀: 2개" in view.status.currentMessage()


# ── 03 · 12: 시트별 기억 ─────────────────────────────────────────────────────

ITEM_A = [["Code", "ItemID", "Name"], ["c1", "100", "칼"], ["c2", "200", "검"]]
ITEM_B = [["Code", "ItemID", "Name"], ["c1", "100", "칼!"], ["c2", "200", "검"]]
# Reward 의 ItemID 는 외래 키(중복) — 키로 쓰면 행이 대부분 빠진다
REW_A = [["RewardID", "ItemID", "Count"], ["r1", "100", "2"], ["r2", "100", "3"], ["r3", "200", "1"]]
REW_B = [["RewardID", "ItemID", "Count"], ["r1", "100", "9"], ["r2", "100", "7"], ["r3", "200", "1"]]


@pytest.fixture
def three_sheets(tmp_path):
    a = _xlsx(tmp_path / "a.xlsx", {"Item": ITEM_A, "Reward": REW_A})
    b = _xlsx(tmp_path / "b.xlsx", {"Item": ITEM_B, "Reward": REW_B})
    return a, b


def test_key_chosen_on_one_sheet_does_not_leak_to_another(win, three_sheets):
    a, b = three_sheets
    view = _open(win, a, b)
    _goto_sheet(view, "Item")
    view._on_key_col_changed(1)
    assert _wait(lambda: view._key_col == 1 and _compared(view))
    assert load_sheet_key2(a, "Item") == (0, 1, "ItemID")
    assert load_key_prefs() == (0, 0), "사용자 키 변경이 전역 기본을 바꿨다 — 다른 시트로 번진다"

    _goto_sheet(view, "Reward")
    assert view._key_col == 0, "Item 시트의 키가 Reward 시트로 번졌다"
    vals = _changed_values(view)
    assert ("2", "9") in vals.values() and ("3", "7") in vals.values(), vals

    _goto_sheet(view, "Item")
    assert view._key_col == 1, "돌아오면 그 시트의 키가 다시 적용돼야 한다"


def test_key_memory_survives_reopening_per_sheet(win, three_sheets):
    a, b = three_sheets
    view = _open(win, a, b)
    _goto_sheet(view, "Reward")
    view._on_key_col_changed(2)
    assert _wait(lambda: view._key_col == 2 and _compared(view))
    win._new_tab()
    win._close_tab(win.tabs.indexOf(view))
    view2 = _open(win, a, b)
    assert view2 is not view
    _goto_sheet(view2, "Item")
    assert view2._key_col == 0
    _goto_sheet(view2, "Reward")
    assert view2._key_col == 2


def test_exclusion_memory_is_per_sheet(win, three_sheets):
    a, b = three_sheets
    view = _open(win, a, b)
    _goto_sheet(view, "Item")
    view._on_columns_exclude_set([1], True)
    assert load_sheet_excluded2(a, "Item") == ["ItemID"]
    _goto_sheet(view, "Reward")
    assert view._excluded_cols == set(), "Item 시트의 제외 열이 Reward 시트로 번졌다"
    _goto_sheet(view, "Item")
    assert view._excluded_cols == {1}


def test_legacy_file_memory_moves_to_the_sheet_the_file_opens_on(win, three_sheets):
    """옛 파일 단위 기억은 그 파일이 처음 열리는 시트에만 이어 쓰고, 그 시트의 기억으로 옮긴다."""
    a, b = three_sheets
    prefs_mod.save_last_sheet(a, "Item")
    save_last_key(a, 0, 1, "ItemID")
    save_last_excluded(a, ["Name"])
    view = _open(win, a, b)
    assert view._current_sheet == "Item"
    assert view._key_col == 1, "옛 기억이 처음 여는 시트에 이어지지 않았다"
    assert view._excluded_cols == {2}
    assert load_sheet_key2(a, "Item") == (0, 1, "ItemID"), "시트 기억으로 옮겨지지 않았다"
    _goto_sheet(view, "Reward")
    assert view._key_col == 0 and view._excluded_cols == set(), "옛 기억이 다른 시트로 번졌다"


def test_legacy_memory_is_ignored_once_the_file_has_sheet_memory(win, three_sheets):
    a, b = three_sheets
    prefs_mod.save_last_sheet(a, "Item")
    prefs_mod.save_sheet_key2(a, "Reward", 0, 2, "Count")
    save_last_key(a, 0, 1, "ItemID")          # 다른 버전이 남긴 파일 단위 기억
    view = _open(win, a, b)
    assert view._current_sheet == "Item"
    assert view._key_col == 0


def test_single_sheet_file_still_reads_the_old_file_memory(win, tmp_path):
    a = _xlsx(tmp_path / "a.xlsx", {"S": ITEM_A})
    b = _xlsx(tmp_path / "b.xlsx", {"S": ITEM_B})
    save_last_key(a, 0, 1, "ItemID")
    view = _open(win, a, b)
    assert view._key_col == 1
    view._on_key_col_changed(2)
    assert _wait(lambda: view._key_col == 2 and _compared(view))
    assert load_last_key(a) == (0, 2), "3파일이 읽는 파일 단위 기억도 남겨야 한다"


# ── 04: 키 행을 바꾸면 열 매칭을 다시 ─────────────────────────────────────────

def test_key_row_change_rematches_columns(win, tmp_path):
    a = _xlsx(tmp_path / "a.xlsx", {"S": [["설명", "이름설명", "값설명"], ["ID", "Name", "V"],
                                          ["1", "a", "10"], ["2", "b", "20"]]})
    # B 의 1행에만 '비고' 가 더 있다 — 열 수가 같으면 바뀐 이름도 데이터로 짝지어 갈라지지 않는다(v239)
    b = _xlsx(tmp_path / "b.xlsx", {"S": [["설명", "이름설명(수정)", "값설명", "비고"], ["ID", "Name", "V"],
                                          ["1", "a", "10"], ["2", "b", "21"]]})
    view = _open(win, a, b)
    assert any(None in t for t in (view._diff_col_meta or [])), "전제: 1행 기준이면 열이 갈라진다"
    view._on_key_row_changed(1)
    assert _wait(lambda: view._key_row == 1 and _compared(view))
    assert (view._diff_col_meta or [])[:3] in ([], [(0, 0), (1, 1), (2, 2)]), view._diff_col_meta
    cells = {(r, c) for r, row in enumerate(view._diff_matrix) for c, cell in enumerate(row)
             if cell[0] != "same" and r > view._key_row}
    assert cells == {(3, 2)}, cells


def test_key_row_change_keeps_the_same_file_key_column(win, tmp_path):
    """열 매칭이 바뀌어 화면 열 번호가 달라져도 키는 같은 파일 열에 남는다."""
    a = _xlsx(tmp_path / "a.xlsx", {"S": [["x", "ID", "V"], ["N", "ID", "V"], ["q", "1", "a"]]})
    b = _xlsx(tmp_path / "b.xlsx", {"S": [["x", "new", "ID", "V"], ["N", "new", "ID", "V"],
                                          ["q", "z", "1", "b"]]})
    view = _open(win, a, b)
    view._on_key_col_changed(next(c for c, t in enumerate(view._diff_col_meta) if t == (1, 2)))
    assert _wait(lambda: _compared(view) and view._key_col >= 0)
    view._on_key_row_changed(1)
    assert _wait(lambda: view._key_row == 1 and _compared(view))
    assert view._diff_col_meta[view._key_col] == (1, 2), (view._key_col, view._diff_col_meta)



# ── 검수 보완 F7: 옛 버전이 남긴 기억 ───────────────────────────────────────────

def _old_prefs(**fields):
    """옛 버전(v236 이전)이 남긴 prefs — 전역 키 표시(key_prefs_explicit) 없이 쓴다."""
    prefs_mod._update_prefs(lambda c: c.update(fields))


def test_a_stale_global_key_from_an_old_version_is_not_the_default(win, three_sheets, tmp_path):
    """옛 버전은 키를 바꿀 때마다 전역 key_col 을 덮어썼다 — 그 값이 기억 없는 모든 시트·새 파일의 키가
    되고(행 대부분 제외), 되돌릴 화면도 없었다. 표시 없는 전역 키는 읽지 않는다."""
    _old_prefs(key_row=0, key_col=1)
    assert load_key_prefs() == (0, 0)
    a, b = three_sheets
    view = _open(win, a, b)
    _goto_sheet(view, "Reward")
    assert view._key_col == 0, "옛 전역 키(B열)로 열렸다"
    n_a = _xlsx(tmp_path / "n_a.xlsx", {"S": REW_A})
    n_b = _xlsx(tmp_path / "n_b.xlsx", {"S": REW_B})
    v2 = _open(win, n_a, n_b)
    assert v2._key_col == 0
    prefs_mod.save_key_prefs(0, 1)                     # 이 버전에서 일부러 쓴 전역 키는 따른다
    assert load_key_prefs() == (0, 1)


def test_legacy_key_goes_to_the_first_data_sheet_not_the_last_viewed(win, three_sheets):
    """원래 사고 순서(Item 에서 ItemID 키 → Reward 로 이동)가 남긴 기억 — 마지막으로 본 Reward 가 아니라
    첫 데이터 시트 Item 에 잇는다. Reward 는 자기 기본 키로 열린다."""
    a, b = three_sheets
    _old_prefs(last_keys={prefs_mod.os.path.abspath(a): [0, 1, "ItemID"],
                          prefs_mod.os.path.abspath(b): [0, 1, "ItemID"]},
               last_sheets={prefs_mod.os.path.abspath(a): "Reward",
                            prefs_mod.os.path.abspath(b): "Reward"})
    view = _open(win, a, b)
    assert view._current_sheet == "Reward"
    assert view._key_col == 0, "옛 기억이 마지막으로 본 시트(외래 키)에 붙었다"
    assert load_sheet_key2(a, "Reward") is None
    _goto_sheet(view, "Item")
    assert view._key_col == 1
    assert load_sheet_key2(a, "Item") == (0, 1, "ItemID")
    assert load_last_key(a) is None, "여러 시트 파일의 파일 단위 기억을 옮긴 뒤에도 남겼다"


def test_legacy_key_needs_the_named_column_on_that_sheet(win, tmp_path):
    a = _xlsx(tmp_path / "a.xlsx", {"Reward": REW_A, "Item": ITEM_A})
    b = _xlsx(tmp_path / "b.xlsx", {"Reward": REW_B, "Item": ITEM_B})
    save_last_key(a, 0, 2, "Nope")                     # 첫 시트 머리글에 없는 이름
    view = _open(win, a, b)
    assert view._current_sheet == "Reward" and view._key_col == 0
    assert load_sheet_key2(a, "Reward") is None


def test_multi_sheet_file_keeps_no_file_level_memory(win, three_sheets):
    """여러 시트 파일은 파일 단위 기억을 남기지 않는다 — 시트 기억(상한 300)이 먼저 밀려나면 남은 파일
    기억(상한 50)이 되살아나 다른 시트로 번졌다."""
    a, b = three_sheets
    view = _open(win, a, b)
    _goto_sheet(view, "Item")
    view._on_key_col_changed(1)
    assert _wait(lambda: view._key_col == 1 and _compared(view))
    view._on_columns_exclude_set([2], True)
    assert load_sheet_key2(a, "Item") == (0, 1, "ItemID")
    assert load_last_key(a) is None and prefs_mod.load_last_excluded(a) is None
    # 시트 기억이 모두 밀려난 뒤에도 다른 시트로 번지지 않는다
    prefs_mod._update_prefs(lambda c: c.update(last_sheet_keys={}, last_sheet_excluded={}))
    view2 = _open(win, b, a)
    _goto_sheet(view2, "Reward")
    assert view2._key_col == 0


def test_key_change_still_reports_dropped_rows(win, tmp_path):
    """키를 바꿔 다시 비교해도 키 중복으로 빠진 행을 상태바에 알린다(검수 보완 F8 — 처음 비교에서만 알렸다)."""
    a = _xlsx(tmp_path / "a.xlsx", {"S": REW_A})
    b = _xlsx(tmp_path / "b.xlsx", {"S": REW_B})
    view = _open(win, a, b)
    view._on_key_col_changed(1)                      # ItemID — 중복(100 두 번)
    assert _wait(lambda: view._key_col == 1 and _compared(view))
    msg = view.status.currentMessage()
    assert msg.startswith("키: ") and "키가 중복되거나 비어 있는 행" in msg, msg
