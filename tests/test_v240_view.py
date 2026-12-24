# -*- coding: utf-8 -*-
"""v240 상태바 — 비교 결과 요약(수정된 셀 · 새 행 · 삭제된 행 · 새 열 · 삭제된 열)과 탭마다 따로 두는 문구. 합성 데이터만 쓴다."""
import json
import os
import random
import threading

import pytest

from excelmerge import diff3_view, diff_view
from excelmerge.change_nav import ChangeCounts, change_counts, one_sided_cols
from excelmerge.constants import DIR_A2B, DIR_B2A
from excelmerge.diff3_view import Diff3View
from excelmerge.folder_view import FolderCompareView
from excelmerge.statusbar import StatusBar, TabStatus
from test_v240_nav import _book, _done, _key, _open, _open3, _wait, win  # noqa: F401  win 은 fixture

USAGE = "셀 선택 후 우클릭 → 병합 준비 → 저장"
STOCK = [["Artikel", "Lager", "Menge", "Preis"],
         *[[f"P-{i:03}", "Köln" if i % 2 else "Graz", i * 3, i * 1.5] for i in range(1, 11)]]


def _copy(rows):
    return [r[:] for r in rows]


def _parts(status):
    """상태바 문구를 항목으로 나눈 목록."""
    return status.currentMessage().split("  | ")


def _summary(v):
    return _parts(v.status)[0].removeprefix("비교 완료: ")


def _size(v):
    return f"{len(v._matrix if isinstance(v, Diff3View) else v._diff_matrix)}행 × "


# ── 세기 ────────────────────────────────────────────────────────────────────

BOTH, ONLY_A, ONLY_B = (1, 1), (1, None), (None, 1)


@pytest.mark.parametrize("masks, keep, meta, one, want", [
    ([0b011, 0b100], 0b111, [BOTH, BOTH], {}, (3, 0, 0, 0, 0)),
    ([0b111, 0b111, 0b010], 0b111, [ONLY_B, ONLY_A, BOTH], {}, (1, 1, 1, 0, 0)),
    ([0b100, 0b101], 0b111, [BOTH, BOTH], {2: (None, 2)}, (1, 0, 0, 1, 0)),           # 새 열과 수정된 셀
    ([0b110, 0b110], 0b111, [BOTH, BOTH], {1: (1, None), 2: (None, 1)}, (0, 0, 0, 1, 1)),
    ([0b100, 0b001], 0b011, [ONLY_B, BOTH], {}, (1, 0, 0, 0, 0)),                     # 변경이 제외 열에만 있는 새 행
    ([0b100], 0b011, [BOTH], {2: (None, 2)}, (0, 0, 0, 0, 0)),                        # 제외한 새 열
    ([0b100, 0], 0b111, [ONLY_B, BOTH], {2: (None, 2)}, (0, 1, 0, 0, 0)),             # 새 행 안의 새 열
    ([], 0, [], {}, (0, 0, 0, 0, 0)),
])
def test_change_counts(masks, keep, meta, one, want):
    assert tuple(change_counts(masks, keep, meta, one, 0)) == want


def test_three_way_counts_are_relative_to_the_middle_file():
    meta = [(1, None, None), (1, None, 1), (None, 1, 1), (None, 1, None), (1, 1, 1)]
    one = {1: (1, None, None), 2: (2, 2, None)}
    assert change_counts([0b111] * 5, 0b111, meta, one, 1) == ChangeCounts(1, 2, 2, 1, 1)


def test_one_sided_columns_by_name_by_position_and_with_an_empty_file():
    assert one_sided_cols([(0, 0), (1, None), (None, 1)], (), 3) == {1: (1, None), 2: (None, 1)}
    assert one_sided_cols(None, ([["a", "b"]], [["a", "b", "c"]]), 3) == {2: (None, 2)}
    assert one_sided_cols(None, ([], [["a", "b"]]), 2) == {}


def test_the_text_leaves_out_what_is_zero():
    assert ChangeCounts(1234, 2, 3, 1, 1).text() == "수정된 셀 1,234개 · 새 행 2개 · 삭제된 행 3개 · 새 열 1개 · 삭제된 열 1개"
    assert ChangeCounts(new_rows=1).text() == "새 행 1개"
    assert ChangeCounts().text() == "변경된 셀 없음"


# ── 2파일 문구 ───────────────────────────────────────────────────────────────

def test_an_added_row_is_one_new_row(win, tmp_path):  # noqa: F811
    v = _open(win, tmp_path, STOCK, [*STOCK, ["P-011", "Wien", 4, 9.5]])
    assert _parts(v.status) == ["비교 완료: 새 행 1개", _size(v) + "4열", USAGE]


def test_identical_files_offer_no_usage(win, tmp_path):  # noqa: F811
    v = _open(win, tmp_path, STOCK, STOCK)
    assert _parts(v.status) == ["비교 완료: 변경된 셀 없음", _size(v) + "4열"]


def test_size_has_thousands_separators(win, tmp_path):  # noqa: F811
    rows = [["n", "v"], *[[i, "x"] for i in range(1200)]]
    v = _open(win, tmp_path, rows, rows)
    assert _parts(v.status)[-1] == f"{len(v._diff_matrix):,}행 × 2열" and "," in _parts(v.status)[-1]


def _edited():
    b = _copy(STOCK)
    b[2][1] = "Linz"
    del b[5]
    return [*b, ["P-011", "Wien", 4, 9.5]]


def test_the_summary_through_stage_undo_save_refresh_and_key(win, tmp_path):  # noqa: F811
    v = _open(win, tmp_path, STOCK, _edited())
    assert _summary(v) == "수정된 셀 1개 · 새 행 1개 · 삭제된 행 1개"
    assert _key(v, "Alt+Down").startswith("변경 1/3")
    new = next(r for r, m in enumerate(v._diff_row_meta) if m[0] is None)
    t = v.panel_b.table
    v.diff_only_btn.setChecked(False)
    t._move_current_cell(new, 0)
    t.selectRow(new)
    v._stage_selected(DIR_B2A)
    assert v._staged and v._change_counts().text() == "수정된 셀 1개 · 새 행 1개 · 삭제된 행 1개"
    assert _parts(v.status)[0].startswith("병합 준비: 셀 ")
    v._undo()
    assert not v._staged and v._change_counts().new_rows == 1
    t.selectRow(new)
    v._stage_selected(DIR_B2A)
    v._save_staged("a")
    assert _wait(lambda: not v._saving_now() and _done(v)())
    parts = _parts(v.status)
    assert parts[0] == "비교 완료: 수정된 셀 1개 · 삭제된 행 1개" and "저장 후 다시 비교함" in parts
    assert len(v._change_stops()) == 2
    v._run_refresh()
    assert _wait(_done(v)) and _summary(v) == "수정된 셀 1개 · 삭제된 행 1개"
    v.status.clearMessage()
    v._on_key_col_changed(1)
    assert _wait(lambda: v.status.currentMessage().startswith("키: "))
    parts = _parts(v.status)
    assert "B열" in parts[0] and parts[1] == v._change_counts().text() and _size(v) + "4열" in parts


@pytest.mark.parametrize("three", [False, True])
def test_excluding_a_column_uses_the_same_form(win, tmp_path, three):  # noqa: F811
    b = _edited()
    b[3][2] = 999
    v = _open3(win, tmp_path, b, STOCK, STOCK) if three else _open(win, tmp_path, STOCK, b)
    table = next(iter(v.panels.values())).table
    table.columns_exclude_set.emit([2], True)
    want = ["비교 제외 열: C", "수정된 셀 1개 · 새 행 1개 · 삭제된 행 1개"]
    assert _parts(v.status) == want + (["충돌 0(미해결 0) · 병합 준비 0 · 병합됨 0"] if three else [])
    assert v.status.currentMessage().count("|") == v.status.currentMessage().count("  | ")
    table.columns_exclude_set.emit([2], False)
    assert _parts(v.status)[:2] == ["비교 제외 열: 없음", "수정된 셀 2개 · 새 행 1개 · 삭제된 행 1개"]


@pytest.mark.parametrize("seed", range(6))
def test_the_items_add_up_to_the_navigation_stops(win, tmp_path, seed):  # noqa: F811
    rng = random.Random(seed)
    a = [["Ref", *[f"campo{c}" for c in range(5)]],
         *[[f"R{i}", *[rng.randint(0, 9) for _ in range(5)]] for i in range(30)]]
    b = _copy(a)
    for _ in range(12):
        b[rng.randrange(1, len(b))][rng.randrange(1, 6)] = f"neu{rng.random():.3f}"
    for _ in range(3):
        del b[rng.randrange(1, len(b))]
        b.insert(rng.randrange(1, len(b)), [f"N{rng.random():.6f}", 1, 2, 3, 4, 5])
    if seed % 2:
        b = [[*r[:3], "extra" if i == 0 else i, *r[3:]] for i, r in enumerate(b)]
    if seed % 3 == 0:
        b = [r[:2] + r[3:] for r in b]
    v = _open(win, tmp_path, a, b)
    assert sum(v._change_counts()) == len(v._change_stops()) > 6
    v.panel_a.table.columns_exclude_set.emit([1, 4], True)
    assert sum(v._change_counts()) == len(v._change_stops()) > 0


def test_a_headerless_number_table_with_an_added_last_column(win, tmp_path):  # noqa: F811
    a = [[i * 10 + c for c in range(3)] for i in range(1, 8)]
    v = _open(win, tmp_path, a, [[*r, r[0] + 500] for r in a])
    assert _summary(v) == "새 열 1개" and len(v._change_stops()) == 1


def test_a_sheet_in_one_file_only_is_rows(win, tmp_path):  # noqa: F811
    v = _open(win, tmp_path, {"Q1": STOCK}, {"Q1": STOCK, "Q2": STOCK[:4]})
    v.status.clearMessage()
    v.sheet_tabs.setCurrentIndex(1)
    assert _wait(_done(v)) and _summary(v) == "새 행 4개"


@pytest.mark.parametrize("ext", ["csv", "json"])
def test_text_files_are_summarised_the_same_way(win, tmp_path, ext):  # noqa: F811
    paths = []
    for name, rows in (("a", STOCK), ("b", _edited())):
        p = tmp_path / f"{name}.{ext}"
        if ext == "csv":
            p.write_text("\n".join(",".join(map(str, r)) for r in rows), encoding="utf-8")
        else:
            p.write_text(json.dumps([dict(zip(rows[0], r)) for r in rows[1:]], ensure_ascii=False), encoding="utf-8")
        paths.append(str(p))
    v = win.open_file_compare(*paths)
    assert _wait(_done(v)) and _summary(v) == "수정된 셀 1개 · 새 행 1개 · 삭제된 행 1개"


# ── 안내의 순서 ──────────────────────────────────────────────────────────────

def _place(parts, *starts):
    """starts 로 시작하는 항목들의 자리 — 이 순서대로 늘어서야 한다."""
    at = [next(i for i, p in enumerate(parts) if p.startswith(s)) for s in starts]
    assert at == sorted(at), parts


def test_warnings_come_first_and_size_and_usage_last(win, tmp_path):  # noqa: F811
    title = [["Informe de existencias"], []]
    a = [*title, *STOCK, ["P-001", "Bonn", 1, 1]]                      # 키가 겹치는 행
    b = _copy(a)
    b[4][2] = 77
    b = [[*r, "x"] if i > 1 else r for i, r in enumerate(b)]
    v = _open(win, tmp_path, a, b)
    v._value_note = "  | 값 외 차이: 수식 4개"
    v._redraw_status()
    parts = _parts(v.status)
    _place(parts, "비교 완료: ", "⚠ 키가 중복되거나", "값 외 차이: 수식 4개", "머리글: 3행(자동)", _size(v), USAGE)
    assert parts[-1] == USAGE


def test_a_late_note_never_covers_another_message(win, tmp_path):  # noqa: F811
    v = _open(win, tmp_path, STOCK, _edited())
    v.status.showMessage("복사 완료: 1행 × 1열")
    v._value_note = "  | 값 외 차이: 수식 4개"
    v._redraw_status()
    assert v.status.currentMessage() == "복사 완료: 1행 × 1열"


def test_returning_to_a_prepared_sheet(win, tmp_path):  # noqa: F811
    b = _copy(STOCK)
    b[2][1] = "Linz"
    v = _open(win, tmp_path, {"Norte": STOCK, "Sur": STOCK}, {"Norte": b, "Sur": STOCK})
    assert _key(v, "Alt+Down").startswith("변경 1/1")
    v._stage_selected(DIR_A2B)
    v.status.clearMessage()
    v.sheet_tabs.setCurrentIndex(1)
    assert _wait(_done(v)) and _summary(v) == "변경된 셀 없음"
    v.sheet_tabs.setCurrentIndex(0)
    assert _parts(v.status)[:3] == ["비교 완료: 수정된 셀 1개", "병합 준비 셀 1개 유지됨", _size(v) + "4열"]


# ── 3파일 문구 ───────────────────────────────────────────────────────────────

def test_three_way_summary_and_conflicts(win, tmp_path):  # noqa: F811
    left, right = _copy(STOCK), _copy(STOCK)
    left[2][1], right[2][1] = "Linz", "Wels"                           # 충돌
    del right[5]                                                       # 오른쪽이 지운 행
    left.append(["P-011", "Wien", 4, 9.5])                             # 왼쪽만 만든 행
    for side in (left, right):
        side.append(["P-012", "Brno", 6, 2.5])                         # 양쪽이 만든 행
    v = _open3(win, tmp_path, left, STOCK, right)
    assert _parts(v.status) == ["비교 완료: 수정된 셀 1개 · 새 행 2개 · 삭제된 행 1개",
                                "충돌 1(미해결 1) · 병합 준비 0 · 병합됨 0", _size(v) + "4열"]
    conflict = next(iter(v._open_conflicts()))
    v.panel_l.table._move_current_cell(*conflict)
    v._stage_selected("l>b")
    parts = _parts(v.status)
    assert parts[0] == "왼쪽 → 가운데 병합 준비: 셀 1개"
    assert parts[-2:] == ["비교 완료: 수정된 셀 1개 · 새 행 2개 · 삭제된 행 1개",
                          "충돌 1(미해결 0) · 병합 준비 1 · 병합됨 0"]


def test_three_way_columns(win, tmp_path):  # noqa: F811
    left = [[*r[:2], "Notiz" if i == 0 else f"n{i}", *r[2:]] for i, r in enumerate(STOCK)]
    right = [r[:3] for r in STOCK]
    v = _open3(win, tmp_path, left, STOCK, right)
    assert _summary(v) == "새 열 1개 · 삭제된 열 1개"


def test_three_way_notes_follow_the_two_way_order(win, tmp_path):  # noqa: F811
    title = [["Bericht"], []]
    base = [*title, *STOCK, ["P-001", "Bonn", 1, 1]]
    left = _copy(base)
    left[4][2] = 77
    v = _open3(win, tmp_path, left, base, base)
    v._value_note = "  | 값 외 차이: 수식 4개"
    v._redraw_status()
    _place(_parts(v.status), "비교 완료: ", "충돌 ", "⚠ ", "값 외 차이: 수식 4개", "머리글: ", _size(v))


# ── 시트 탭 툴팁 ─────────────────────────────────────────────────────────────

def test_sheet_tip_matches_the_status_bar_and_unopened_sheets_have_no_count(win, tmp_path):  # noqa: F811
    v = _open(win, tmp_path, {"Q1": STOCK, "Q2": STOCK, "Q3": STOCK}, {"Q1": _edited(), "Q2": STOCK, "Q3": _edited()})
    assert _wait(lambda: v._sheet_check == "done")
    tips = [v.sheet_tabs.tabToolTip(i).split("\n")[0] for i in range(3)]
    assert tips[0] == _summary(v)
    assert tips[2] == "변경된 시트입니다. 시트를 열면 변경 개수를 표시합니다."


# ── 탭별 상태바 ──────────────────────────────────────────────────────────────

def _bar(status):
    """(문구, 막대 값 또는 None)."""
    return status.currentMessage(), None if status._bar.isHidden() else status._bar.value()


def test_only_the_front_tab_reaches_the_window(qapp):
    bar = StatusBar()
    a, b = TabStatus(bar), TabStatus(bar)
    seen = []
    b.messageChanged.connect(seen.append)
    bar.show_tab(a)
    a.showMessage("A 문구")
    b.showMessage("B 문구")
    b.showMessage("B 문구")
    b.set_progress(3, 10)
    assert _bar(bar) == ("A 문구", None) and b.currentMessage() == "B 문구" and seen == ["B 문구"]
    bar.show_tab(b)
    assert _bar(bar) == ("B 문구", 3)
    a.set_progress(7, 10)
    a.showMessage("A 다음")
    assert _bar(bar) == ("B 문구", 3)
    bar.show_tab(a)
    assert _bar(bar) == ("A 다음", 7)
    a.end_progress()
    bar.show_tab(b)
    b.end_progress()
    bar.show_tab(a)
    assert _bar(bar) == ("A 다음", None)
    bar.show_tab(None)
    assert _bar(bar) == ("", None)


def test_owner_rules_hold_per_tab(qapp):
    bar = StatusBar()
    tab, read, save = TabStatus(bar), object(), object()
    bar.show_tab(tab)
    tab.showMessage("저장 중...", owner=save)
    tab.begin_busy(owner=save)
    tab.discard_progress(read)              # 다른 작업은 지우지 못한다
    assert tab.currentMessage() == bar.currentMessage() == "저장 중..." and not bar._bar.isHidden()
    tab.showMessage("저장 중...")           # 글자가 같아도 새로 띄운 문구다
    tab.discard_progress(save)
    assert bar.currentMessage() == "저장 중..." and bar._bar.isHidden()


def test_a_cleared_window_message_brings_back_the_tab_message(qapp):
    bar = StatusBar()
    tab = TabStatus(bar)
    bar.show_tab(tab)
    tab.showMessage("비교 완료: 새 행 1개  | 3행 × 2열")
    bar.showMessage("업데이트 확인 중...")
    bar.clearMessage()
    assert bar.currentMessage() == tab.currentMessage() == "비교 완료: 새 행 1개  | 3행 × 2열"
    assert "새 행 1개<br>3행" in bar.toolTip()
    tab.clearMessage()
    assert bar.currentMessage() == "" and bar.toolTip() == "", "탭이 지운 문구가 되살아났다"


def _pair(tmp_path, name, a, b, file="x.xlsx"):
    out = []
    for side, rows in (("a", a), ("b", b)):
        d = tmp_path / name / side
        d.mkdir(parents=True)
        out.append(_book(d / file, rows))
    return out


def test_each_tab_shows_its_own_message(win, tmp_path):  # noqa: F811
    one = win.open_file_compare(*_pair(tmp_path, "one", STOCK, _edited()))
    assert _wait(_done(one))
    two = win.open_merge3(*(_book(tmp_path / f"{n}.xlsx", r) for n, r in (("l", _edited()), ("m", STOCK), ("r", STOCK))))
    assert _wait(_done(two))
    folder = win.open_folder_compare(str(tmp_path / "one" / "a"), str(tmp_path / "one" / "b"))
    assert _wait(lambda: folder.status.currentMessage().startswith("폴더 비교 완료"))
    empty = win._new_tab()
    want = {v: v.status.currentMessage() for v in (one, two, folder, empty)}
    assert len(set(want.values())) == 4 and want[empty].startswith("파일을 선택하면")
    for v in (two, one, folder, empty, folder, two, empty, one):
        win.tabs.setCurrentWidget(v)
        assert win.status.currentMessage() == want[v]
    assert _key(one, "Alt+Down").startswith("변경 1/3")
    win.tabs.setCurrentWidget(two)
    win.tabs.setCurrentWidget(one)
    assert win.status.currentMessage().startswith("변경 1/3")
    win._close_tab(win.tabs.indexOf(one))
    assert win.status.currentMessage() == win.tabs.currentWidget().status.currentMessage() != ""


def test_a_tab_working_behind_leaves_the_front_alone(win, tmp_path):  # noqa: F811
    front = win.open_file_compare(*_pair(tmp_path, "one", STOCK, _edited()))
    assert _wait(_done(front))
    back = win.open_file_compare(*_pair(tmp_path, "two", STOCK, [*STOCK, ["P-011", "Wien", 4, 9.5]]))
    win.tabs.setCurrentWidget(front)
    text, seen = _key(front, "Alt+Down"), []
    win.status.messageChanged.connect(seen.append)
    assert _wait(_done(back)) and _summary(back) == "새 행 1개"
    back._staged.update({(len(back._diff_matrix) - 1, c): DIR_B2A for c in range(4)})
    back._save_staged("a")
    assert back.status.currentMessage() == "저장 중..."
    assert _wait(lambda: not back._saving_now() and _done(back)())
    assert not seen, "뒤 탭의 비교 · 저장 문구가 앞 탭에 나왔다"
    folder = win.open_folder_compare(str(tmp_path / "one" / "a"), str(tmp_path / "one" / "b"))
    win.tabs.setCurrentWidget(front)
    assert _wait(lambda: folder.status.currentMessage().startswith("폴더 비교 완료"))
    assert win.status.currentMessage() == text and win.status._bar.isHidden()
    win.tabs.setCurrentWidget(back)
    assert win.status.currentMessage().startswith("비교 완료: 변경된 셀 없음")
    win.tabs.setCurrentWidget(folder)
    assert win.status.currentMessage().startswith("폴더 비교 완료")


def test_replacing_an_empty_tab_keeps_the_bar_in_step(win, tmp_path):  # noqa: F811
    (tmp_path / "docs").mkdir()
    win._new_tab()
    win._convert_to_folder(win.tabs.currentWidget(), "a", str(tmp_path / "docs"))
    folder = win.tabs.currentWidget()
    assert isinstance(folder, FolderCompareView) and win.status.front is folder.status
    assert win.status.currentMessage() == folder.status.currentMessage()
    win._new_tab()
    v = _open3(win, tmp_path, _edited(), STOCK, STOCK)
    assert win.status.front is v.status and win.status.currentMessage() == v.status.currentMessage()


@pytest.mark.parametrize("three", [False, True])
def test_formulas_read_behind_another_tab_still_reach_the_message(win, tmp_path, monkeypatch, three):  # noqa: F811
    a = _copy(STOCK)
    a[2][2] = "=1+2"
    release = threading.Event()
    v = _open3(win, tmp_path, STOCK, a, STOCK) if three else _open(win, tmp_path, a, STOCK)
    cls = diff3_view.Formula3Worker if three else diff_view.FormulaFlagWorker
    run = cls.run

    def late(self):
        assert release.wait(10)
        run(self)

    monkeypatch.setattr(cls, "run", late)
    _key(v, "Alt+Down")
    v._stage_selected("l>b" if three else DIR_B2A)
    assert v._staged and "수식" not in v.status.currentMessage()
    win._new_tab()
    front = win.status.currentMessage()
    release.set()
    assert _wait(lambda: "수식 1개" in v.status.currentMessage()), v.status.currentMessage()
    assert win.status.currentMessage() == front
    win.tabs.setCurrentWidget(v)
    assert "수식 1개" in win.status.currentMessage()


# ── 탭 제목 · 툴팁 ───────────────────────────────────────────────────────────

def _tip(w, v):
    return w.tabs.tabToolTip(w.tabs.indexOf(v)).split("\n")


def test_tab_tooltips_tell_same_named_files_apart(win, tmp_path, monkeypatch):  # noqa: F811
    empty = win.tabs.currentWidget()
    assert _tip(win, empty) == [""]
    one, two = _pair(tmp_path, "one", STOCK, STOCK), _pair(tmp_path, "two", STOCK, _edited())
    v = win.open_file_compare(*one)
    assert _wait(_done(v)) and _tip(win, v) == [f"A: {one[0]}", f"B: {one[1]}"]
    w = win.open_file_compare(*two)
    assert _wait(_done(w)) and _tip(win, w) == [f"A: {two[0]}", f"B: {two[1]}"]
    assert win.tabs.tabText(0) == win.tabs.tabText(1) == "x.xlsx"
    v.panel_a.set_path(two[0])                                         # 파일을 바꾸면 툴팁도 바뀐다
    v.panel_a.file_loaded.emit(two[0])
    assert _tip(win, v)[0] == f"A: {two[0]}"
    single = win.open_file_compare(one[0], "")
    assert _tip(win, single) == [f"A: {one[0]}"]
    monkeypatch.chdir(tmp_path)
    folder = win.open_folder_compare("one/a", str(tmp_path).replace("\\", "/") + "/one/b")
    assert _tip(win, folder) == [f"A: {os.path.dirname(one[0])}", f"B: {os.path.dirname(one[1])}"]


def test_three_way_tooltip_has_the_result_only_when_it_is_separate(win, tmp_path):  # noqa: F811
    left, base, right = (_book(tmp_path / f"{n}.xlsx", STOCK) for n in "lmr")
    out = str(tmp_path / "out.xlsx")
    lines = [f"왼쪽: {left}", f"가운데: {base}", f"오른쪽: {right}"]
    v = win.open_merge3(left, base, right)
    assert _tip(win, v) == lines
    w = win.open_merge3(left, base, right, out)
    assert _tip(win, w) == [*lines, f"결과: {out}"]
    for x in (v, w):
        assert _wait(_done(x))


def test_an_ampersand_in_the_file_name_is_shown(win, tmp_path):  # noqa: F811
    v = win.open_file_compare(*_pair(tmp_path, "one", STOCK, STOCK, "R&D.xlsx"))
    assert _wait(_done(v))
    assert win.tabs.tabText(win.tabs.indexOf(v)) == "R&&D.xlsx"        # 탭은 && 를 & 하나로 그린다
    win._new_tab()                                                     # 닫기 단추를 달며 제목을 다시 쓴다
    assert win.tabs.tabText(win.tabs.indexOf(v)) == "R&&D.xlsx"
