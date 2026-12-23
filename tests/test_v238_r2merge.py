# -*- coding: utf-8 -*-
"""v238 2차 — 독립 검증에서 재현된 병합 · 폴더 비교 문제. 합성 데이터만 쓴다.

· 지울 행에 오류값(#N/A 등) 칸이 있으면 행이 지워지지 않고 그 칸만 남은 반쪽 행이 됐다. 로더가 오류값을 빈
  글자로 읽어 그 칸은 준비에 들지 않는데, 저장은 '아직 값이 있는 행' 으로 봤다.
· 새 행의 오류값 칸이 빈칸으로 저장됐다(같은 이유로 준비에서 빠졌다).
· 가져올 값이 오류값인데 '빈칸이 됨' 이라고 알렸다.
· 3파일 완료 창이 값이 없던 서식용 빈 열까지 '비어서 지운 열' 로 셌다.
· P4V 에서 양쪽이 대소문자만 다른 키로 만든 새 행의 칸 하나를 고르면 키가 빈 행이 저장됐다.
· 폴더 비교에서 스캔이 겹치면 앞 스캔 워커가 도는 채로 파괴돼 앱이 죽었다.
"""
import os
import threading
import time

import openpyxl
import pytest
from openpyxl.styles import PatternFill
from PyQt5.QtWidgets import QApplication

from excelmerge import merge_notes as mn
from excelmerge.constants import DIR_A2B, DIR_B2A
from excelmerge.diff3_engine import SRC_LEFT, SRC_RIGHT, compute_diff3, match_columns3
from excelmerge.diff3_workers import write_merge3
from excelmerge.diff_engine import compute_diff, match_columns, usable_col_meta
from excelmerge.loaders import clear_values_cache, load_values_any
from excelmerge.statusbar import StatusBar
from excelmerge.workers import StagedMergeWorker
from native_s1_support import need_native

H = ["ID", "V", "W"]
NA, REF, DIV = "#N/A", "#REF!", "#DIV/0!"
MODES = ["strict", "1", "0"]


def _xlsx(path, sheets, fill=()):
    """fill = 서식만 줄 칸 좌표(값 없음)."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, rows in (sheets if isinstance(sheets, dict) else {"Data": sheets}).items():
        ws = wb.create_sheet(name)
        for r in rows:
            ws.append(r)
        for ref in fill:
            ws[ref].fill = PatternFill("solid", fgColor="FFFF00")
    wb.save(str(path))
    return str(path)


def _cells(path, sheet="Data"):
    wb = openpyxl.load_workbook(path)
    out = [list(r) for r in wb[sheet].iter_rows(values_only=True)]
    wb.close()
    return out


def _wait(pred, timeout=20.0):
    app = QApplication.instance()
    end = time.time() + timeout
    while time.time() < end:
        app.processEvents()
        if pred():
            return True
        time.sleep(0.005)
    return bool(pred())


@pytest.fixture(params=MODES)
def mode(request, monkeypatch):
    if request.param != "0":
        need_native()          # 모듈이 없는 환경(CI)에서는 건너뛴다
    monkeypatch.setenv("EXCELMERGE_NATIVE", request.param)
    return request.param


# ── 2파일 저장 도우미 ────────────────────────────────────────────────────────

def _diff2(a, b, key_col=0, sheet="Data"):
    clear_values_cache()
    da, db = load_values_any(a, None, sheet), load_values_any(b, None, sheet)
    cm = usable_col_meta(match_columns(da, db, 0), key_col)
    m, rm = compute_diff(da, db, key_col, 0, cm)
    return m, rm, cm


def _merge2(a, b, direction=DIR_A2B, pick=lambda r, c, m, rm: True, key_col=0, **kw):
    """바뀐 칸 가운데 pick 인 칸을 준비해 저장한다 → (결과, 워커). 결과 = ('done', 칸 수) 등."""
    m, rm, cm = _diff2(a, b, key_col)
    staged = {(r, c): direction for r, row in enumerate(m) for c, x in enumerate(row)
              if x[0] != "same" and pick(r, c, m, rm)}
    a2b = direction == DIR_A2B
    w = StagedMergeWorker("" if a2b else a, b if a2b else "", m, rm, staged, "Data",
                          a if a2b else b, "Data", cm, **kw)
    got = []
    w.done.connect(lambda n: got.append(("done", n)))
    w.error.connect(lambda e: got.append(("error", e)))
    w.ref_breaks.connect(lambda x: got.append(("ref", x)))
    w.run()
    assert len(got) == 1
    return got[0], w


# ── 1) 소스에 없는 행 삭제 ───────────────────────────────────────────────────

@pytest.mark.parametrize("direction", [DIR_A2B, DIR_B2A])
@pytest.mark.parametrize("err", [NA, REF, DIV])
def test_two_way_row_with_an_error_cell_is_removed(tmp_path, mode, direction, err):
    keep = [H, [1, "a", "x"], [3, "c", err]]
    src = _xlsx(tmp_path / "src.xlsx", keep)
    tgt = _xlsx(tmp_path / "tgt.xlsx", [*keep[:2], [2, "b", err], keep[2], [4, err, "w"]])
    a, b = (src, tgt) if direction == DIR_A2B else (tgt, src)
    got, _w = _merge2(a, b, direction)
    assert got == ("done", 4)                          # 준비한 칸 수(화면의 '대기 중' 과 같다)
    assert _cells(tgt) == keep                         # 양쪽에 있는 3행의 오류값은 그대로


def test_two_way_one_cell_of_the_row_is_enough(tmp_path, mode):
    a = _xlsx(tmp_path / "a.xlsx", [H, [1, "a", "x"]])
    b = _xlsx(tmp_path / "b.xlsx", [H, [1, "a", "x"], [2, "b", NA], [3, "c", NA]])
    got, _w = _merge2(a, b, pick=lambda r, c, m, rm: (r, c) == (2, 1))
    assert got == ("done", 2)
    assert _cells(b) == [H, [1, "a", "x"], [3, "c", NA]]


def test_two_way_value_in_a_target_only_column_goes_with_the_row(tmp_path, mode):
    """받는 파일에만 있는 열에 값이 있어도 행째로 지워진다. 양쪽에 있는 행의 그 열은 그대로다."""
    a = _xlsx(tmp_path / "a.xlsx", [H, [1, "a", "x"]])
    b = _xlsx(tmp_path / "b.xlsx", [["ID", "Memo", "V", "W"], [1, "m1", "a", "x"], [2, "m2", NA, "y"]])
    got, _w = _merge2(a, b, pick=lambda r, c, m, rm: r == 2 and m[r][c][2] == "2")
    assert got[0] == "done"
    assert _cells(b) == [["ID", "Memo", "V", "W"], [1, "m1", "a", "x"]]


def test_rows_in_both_files_are_never_removed(tmp_path, mode):
    """양쪽에 다 있는 행은 값을 비우고 오류값만 남아도 지우지 않는다."""
    a = _xlsx(tmp_path / "a.xlsx", [H, [1, None, None], [2, "b", "y"]])
    b = _xlsx(tmp_path / "b.xlsx", [H, [1, "a", NA], [2, "b", "y"], [3, NA, NA]])
    got, _w = _merge2(a, b)
    assert got[0] == "done"
    assert _cells(b) == [H, [1, None, NA], [2, "b", "y"]]


def test_a_row_in_both_files_is_blanked_not_removed(tmp_path, mode):
    """행 순서 비교에서 상대의 빈 줄로 덮으면 행이 지워져 아래 행이 한 줄씩 당겨졌다."""
    a = _xlsx(tmp_path / "a.xlsx", [["제목", None], ["가", 1], [None, None], ["나", 2], ["다", 3]])
    b = _xlsx(tmp_path / "b.xlsx", [["제목", None], ["가", 1], ["지울줄", 9], ["나", 2], ["다", 3]])
    got, _w = _merge2(a, b, key_col=-1)
    assert got == ("done", 2)
    assert _cells(b) == _cells(a)


def test_a_title_cell_above_the_header_is_blanked_not_removed(tmp_path, mode):
    a = _xlsx(tmp_path / "a.xlsx", [[None, None], ["ID", "V"], [1, "a"]])
    b = _xlsx(tmp_path / "b.xlsx", [["메모", None], ["ID", "V"], [1, "a"]])
    got, _w = _merge2(a, b, key_col=-1)
    assert got == ("done", 1)
    assert _cells(b) == _cells(a)


def test_ref_break_question_counts_the_removed_error_row(tmp_path, mode):
    """지우는 행을 가리키던 수식 — 행이 남던 때는 묻지도 않았다."""
    a = _xlsx(tmp_path / "a.xlsx", [H, [1, "a", "x"], [3, "c", "=1+1"]])
    b = _xlsx(tmp_path / "b.xlsx", [H, [1, "a", "x"], [2, "b", NA], [3, "c", "=A3+1"]])
    before = open(b, "rb").read()
    pick = lambda r, c, m, rm: rm[r][0] is None
    got, _w = _merge2(a, b, pick=pick)
    assert got[0] == "ref" and len(got[1]) == 1
    assert open(b, "rb").read() == before
    got, _w = _merge2(a, b, pick=pick, allow_ref_breaks=True)
    assert got[0] == "done" and [r[0] for r in _cells(b)] == ["ID", 1, 3]


def test_row_order_mode_removes_the_tail_rows(tmp_path, mode):
    a = _xlsx(tmp_path / "a.xlsx", [H, [1, "a", "x"]])
    b = _xlsx(tmp_path / "b.xlsx", [H, [1, "a", "x"], [2, NA, "y"], [3, "c", NA]])
    got, _w = _merge2(a, b, key_col=-1)
    assert got[0] == "done" and _cells(b) == [H, [1, "a", "x"]]


def _write3(tmp_path, left, base, right, decide, **kw):
    """decide(r, c, 칸, 행 메타) → 출처 | None. 가운데 원본에서 결과를 만든다 → (결과 경로, info)."""
    clear_values_cache()
    ps = [_xlsx(tmp_path / f"{n}.xlsx", x, **kw) for n, x in
          (("l", left), ("b", base), ("r", right))]
    data = [load_values_any(p, None, "Data") for p in ps]
    cm = match_columns3(*data)
    m, rm = compute_diff3(*data, 0, 0, cm)
    dec = {(r, c): d for r, row in enumerate(m) for c, x in enumerate(row)
           if x[0] != "same" and (d := decide(r, c, x, rm[r]))}
    out, info = str(tmp_path / "out.xlsx"), {}
    write_merge3(ps[1], out, [("Data", m, rm, cm, dec)], {SRC_LEFT: ps[0], SRC_RIGHT: ps[2]},
                 info=info)
    return out, info


def test_three_way_row_with_an_error_cell_is_removed(tmp_path, mode):
    base = [H, [1, "a", NA], [2, "b", NA], [3, NA, "z"], [4, "d", "w"]]
    out, info = _write3(tmp_path, [base[0], base[1], base[4]], base, base,
                        lambda r, c, x, meta: SRC_LEFT)
    assert _cells(out) == [H, [1, "a", NA], [4, "d", "w"]]
    assert info["counts"]["del_rows"] == 2 and info["counts"]["cells"] == 0


def test_three_way_row_removed_by_both_sides(tmp_path, mode):
    """양쪽이 함께 지운 행 — 칸마다 출처가 달라도 행 삭제다."""
    base = [H, [1, "a", "x"], [2, "b", NA]]
    out, info = _write3(tmp_path, base[:2], base, base[:2],
                        lambda r, c, x, meta: SRC_LEFT if c else SRC_RIGHT)
    assert _cells(out) == base[:2] and info["counts"]["del_rows"] == 1


def test_three_way_partial_removal_keeps_the_rest_of_the_row(tmp_path, mode):
    """행의 일부만 결정된 채 저장되면(행째 확장을 거치지 않은 결정) 고르지 않은 값은 지우지 않는다."""
    base = [H, [1, "a", "x"], [2, "b", "y"]]
    out, info = _write3(tmp_path, base[:2], base, base,
                        lambda r, c, x, meta: SRC_LEFT if c == 1 else None)
    assert _cells(out) == [H, [1, "a", "x"], [2, None, "y"]]
    assert info["counts"]["del_rows"] == 0


# ── 2) 새 행의 오류값 ────────────────────────────────────────────────────────

NEW_ROWS = [[2, NA, "z"], [3, REF, DIV], [4, None, "w"]]


@pytest.mark.parametrize("direction", [DIR_A2B, DIR_B2A])
def test_two_way_new_rows_keep_error_cells(tmp_path, mode, direction):
    src = _xlsx(tmp_path / "src.xlsx", [H, [1, "a", "x"], *NEW_ROWS])
    tgt = _xlsx(tmp_path / "tgt.xlsx", [H, [1, "a", "x"]])
    a, b = (src, tgt) if direction == DIR_A2B else (tgt, src)
    got, _w = _merge2(a, b, direction)
    assert got == ("done", 5)                          # 준비한 칸(보이는 값) 수는 그대로
    assert _cells(tgt) == [H, [1, "a", "x"], *NEW_ROWS]
    ws = openpyxl.load_workbook(tgt)["Data"]
    assert [ws["B3"].data_type, ws["B4"].data_type, ws["C4"].data_type] == ["e"] * 3


def test_new_row_blank_cell_is_not_written(tmp_path, mode):
    """진짜 빈칸(서식만 있는 칸)은 지금처럼 칸을 만들지 않는다."""
    import zipfile
    a = _xlsx(tmp_path / "a.xlsx", [H, [1, "a", "x"], [2, None, "z"]], fill=["B3"])
    b = _xlsx(tmp_path / "b.xlsx", [H, [1, "a", "x"]])
    _merge2(a, b)
    with zipfile.ZipFile(b) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode()
    assert 'r="A3"' in xml and 'r="C3"' in xml and 'r="B3"' not in xml


@pytest.mark.parametrize("src", [SRC_LEFT, SRC_RIGHT])
def test_three_way_new_rows_keep_error_cells(tmp_path, mode, src):
    base = [H, [1, "a", "x"]]
    new = [*base, *NEW_ROWS]
    sides = (new, base) if src == SRC_LEFT else (base, new)
    out, info = _write3(tmp_path, sides[0], base, sides[1], lambda r, c, x, meta: src)
    assert _cells(out) == new and info["counts"]["new_rows"] == 3


def test_three_way_chosen_error_over_a_value_in_a_new_row(tmp_path, mode):
    """양쪽이 만든 새 행에서 오류값 쪽을 고른 충돌 칸."""
    base = [H, [1, "a", "x"]]
    out, _i = _write3(tmp_path, [*base, [2, NA, "z"]], base, [*base, [2, "R", "z"]],
                      lambda r, c, x, meta: SRC_LEFT)
    assert _cells(out) == [*base, [2, NA, "z"]]


# ── 3) 안내 문구 ─────────────────────────────────────────────────────────────

def test_notice_does_not_claim_blank_when_an_error_value_may_come(tmp_path):
    a = _xlsx(tmp_path / "a.xlsx", [H, [1, NA, "x"], [2, None, "x"]])
    b = _xlsx(tmp_path / "b.xlsx", [H, [1, "특별", "x"], [2, "값", "x"]])
    m, rm, cm = _diff2(a, b)
    staged = {(1, 1): DIR_A2B, (2, 1): DIR_A2B}
    text = mn.effects_text(mn.merge_effects(m, rm, cm, staged, mn.layout2(DIR_A2B)))
    assert text == "값이 있던 2칸이 빈칸이나 오류 값(#N/A 등)이 됨"
    _merge2(a, b)
    assert _cells(b) == [H, [1, NA, "x"], [2, None, "x"]]


# ── 4) '비어서 지운 열' ──────────────────────────────────────────────────────

def test_format_only_columns_are_not_counted_as_removed(tmp_path, mode):
    base = [H, [1, "a", "x"], [2, "b", "y"]]
    left = [H, [1, "A", "x"], [2, "b", "y"]]
    out, info = _write3(tmp_path, left, base, base, lambda r, c, x, meta: SRC_LEFT,
                        fill=["E1", "E2", "F2"])
    assert _cells(out)[1][:3] == [1, "A", "x"]
    assert info["counts"]["del_cols"] == 0


def test_a_column_that_lost_its_values_is_counted(tmp_path, mode):
    """머리글 없는 열의 마지막 값이 지워진 행에 있었다 — 값이 있던 열이라 센다."""
    base = [H, [1, "a", "x", None], [2, "b", "y", "tail"]]
    out, info = _write3(tmp_path, base[:2], base, base, lambda r, c, x, meta: SRC_LEFT,
                        fill=["D2"])
    assert info["counts"]["del_rows"] == 1 and info["counts"]["del_cols"] == 1


# ── 5) P4V — 대소문자만 다른 키의 새 행 ──────────────────────────────────────

@pytest.fixture
def win(qapp, monkeypatch):
    from excelmerge import diff3_view as dv
    from excelmerge.main_window import MainWindow
    w = MainWindow()
    w.dialogs = []
    for name in ("information", "warning", "critical", "question"):
        def rec(_p, title, text, *a, _n=name, **k):
            w.dialogs.append((title, text))
            return dv.QMessageBox.Yes if _n == "question" else None
        monkeypatch.setattr(dv.QMessageBox, name, staticmethod(rec))
    w.show()
    yield w
    w.close()
    w.deleteLater()
    qapp.processEvents()


@pytest.mark.parametrize("direction,want", [("l>b", ["Item.X", "p", "q"]),
                                            ("r>b", ["item.x", "p", "r"])])
def test_p4v_case_only_key_conflict_goes_with_the_picked_cell(win, tmp_path, direction, want):
    from PyQt5.QtCore import QItemSelection, QItemSelectionModel
    base = [H, ["a", 1, 2]]
    ps = [_xlsx(tmp_path / f"{n}.xlsx", x) for n, x in (
        ("l", [*base, ["Item.X", "p", "q"]]), ("b", base), ("r", [*base, ["item.x", "p", "r"]]))]
    res = str(tmp_path / "res.xlsx")
    v = win.open_merge3(*ps, res)
    assert _wait(lambda: not v._computing and "비교 완료" in v.status.currentMessage())
    r = next(i for i, row in enumerate(v._matrix) if "Item.X" in row[0])
    t = v.panel_b.table

    def stage(c, d):
        q = QItemSelection()
        q.select(t.model().index(r, c), t.model().index(r, c))
        t.selectionModel().select(q, QItemSelectionModel.ClearAndSelect)
        v._stage_selected(d)

    # 키가 아닌 충돌 칸은 그대로 사람 몫이다
    stage(1, direction)
    src = SRC_LEFT if direction == "l>b" else SRC_RIGHT
    assert v._staged == {(r, 0): src, (r, 1): src}
    assert "새 행의 충돌 1칸은 남김" in v.status.currentMessage()
    # 남긴 칸을 반대쪽으로 골라도 먼저 정한 키는 그대로
    stage(2, "r>b" if direction == "l>b" else "l>b")
    assert v._staged[(r, 0)] == src
    stage(2, direction)
    v._save()
    assert _wait(lambda: not v._saving_now() and os.path.exists(res))
    assert _cells(res) == [H, ["a", 1, 2], want]


# ── 6) 폴더 비교 — 겹친 스캔 ─────────────────────────────────────────────────

def test_overlapping_scans_keep_their_workers_until_they_finish(qapp, tmp_path, monkeypatch):
    """앞 스캔이 도는 중에 새로고침하면 앞 워커의 유일한 참조가 사라져, 스레드가 도는 채로 파괴됐다."""
    from PyQt5 import sip
    from excelmerge import workers
    from excelmerge.folder_view import FolderCompareView
    for d in "ab":
        (tmp_path / d).mkdir()
        (tmp_path / d / "x.csv").write_text(d, encoding="utf-8")
    gate, started, ended = threading.Event(), [], []
    real = workers.compare_folders

    def slow(*a, **k):
        n = len(started)
        started.append(n)
        assert gate.wait(20)
        out = real(*a, **k)
        ended.append(n)
        return out
    monkeypatch.setattr(workers, "compare_folders", slow)
    made = []
    real_worker = workers.FolderScanWorker
    from excelmerge import folder_view as fvm

    def make(*a):
        w = real_worker(*a)
        made.append(sip.unwrapinstance(w))
        return w
    monkeypatch.setattr(fvm, "FolderScanWorker", make)
    from PyQt5.QtCore import QThread
    v = FolderCompareView(StatusBar())
    v.set_folders(str(tmp_path / "a"), str(tmp_path / "b"))
    v._on_refresh()
    v._on_refresh()
    assert _wait(lambda: len(started) == 3)
    held = {sip.unwrapinstance(w) for w in v.findChildren(QThread)}
    assert held == set(made)                           # 도는 워커는 모두 뷰가 들고 있다
    threading.Timer(0.2, gate.set).start()
    v.shutdown()                                       # 마지막 하나가 아니라 모두 기다린다
    assert sorted(ended) == [0, 1, 2]
    assert not any(w.isRunning() for w in v.findChildren(QThread))
    v.deleteLater()
    qapp.processEvents()


def test_finished_scan_workers_are_released(qapp, tmp_path):
    from PyQt5.QtCore import QEvent, QThread
    from excelmerge.folder_view import FolderCompareView
    for d in "ab":
        (tmp_path / d).mkdir()
        (tmp_path / d / "x.csv").write_text(d, encoding="utf-8")
    v = FolderCompareView(StatusBar())
    v.set_folders(str(tmp_path / "a"), str(tmp_path / "b"))
    for _ in range(5):
        v._on_refresh()

    def idle():
        QApplication.sendPostedEvents(None, QEvent.DeferredDelete)
        return not v.findChildren(QThread)
    assert _wait(idle)
    assert [e.rel_path for e in v._entries] == ["x.csv"]
    v.shutdown()
    v.deleteLater()


# ── 화면에서 — 검사 제외 열 · 받는 파일 전용 열이 있어도 행째 삭제 ───────────

@pytest.mark.parametrize("kind", ["two", "three", "p4v"])
def test_excluded_and_target_only_columns_do_not_keep_the_row(win, tmp_path, kind):
    from PyQt5.QtCore import QItemSelection, QItemSelectionModel
    short = [H, [1, "a", "x"]]
    full = [["ID", "V", "Memo", "W"], [1, "a", "m1", "x"], [2, "b", "m2", NA]]
    src, tgt = _xlsx(tmp_path / "src.xlsx", short), _xlsx(tmp_path / "tgt.xlsx", full)
    out = str(tmp_path / "res.xlsx") if kind == "p4v" else tgt
    if kind == "two":
        v = win.open_file_compare(src, tgt)
        assert _wait(lambda: v._diff_matrix and "비교 완료" in v.status.currentMessage())
        table, matrix, stage = v.panel_a.table, v._diff_matrix, lambda: v._stage_selected(DIR_A2B)
        save = lambda: v._save_staged("b")
    else:
        third = _xlsx(tmp_path / "third.xlsx", [*full[:2], [2, "R", "m2", NA]])
        v = win.open_merge3(src, tgt, third, out if kind == "p4v" else "")
        assert _wait(lambda: not v._computing and "비교 완료" in v.status.currentMessage())
        table, matrix, stage = v.panel_b.table, v._matrix, lambda: v._stage_selected("l>b")
        save = v._save
    v._on_columns_exclude_set([1], True)                # V 열 제외
    r = next(i for i, row in enumerate(matrix) if "2" in row[0][1:])
    q = QItemSelection()
    q.select(table.model().index(r, 0), table.model().index(r, 0))
    table.selectionModel().select(q, QItemSelectionModel.ClearAndSelect)
    stage()
    save()
    assert _wait(lambda: any(t == "저장 완료" for t, _m in win.dialogs)), win.dialogs
    assert _cells(out) == full[:2]
    if kind != "two":
        assert "지운 행 1개" in win.dialogs[-1][1] and "고친 칸" not in win.dialogs[-1][1]
