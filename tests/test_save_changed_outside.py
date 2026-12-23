# -*- coding: utf-8 -*-
"""비교 뒤 화면 밖에서 바뀐 파일에 옛 행 번호로 쓰지 않는다 — 2026-12-21 검수 formats-02 · folder-04 · gaps-04.

  formats-02  비교 → 준비 → 밖에서 B 맨 위에 행을 끼움 → 저장하면 ID 2 행이 덮였다.
              이제 3파일과 같은 가드(수정 시각·크기)로 막고 F5 를 안내한다.
  folder-04   폴더 병합으로 덮어쓴 파일을 연 파일 탭 — 준비가 없으면 다시 비교하고,
              있으면 준비를 버리지 않고 저장만 막는다.
  gaps-04     폴더에서 연 파일 탭에서 저장하면 폴더 목록이 그 파일을 다시 판정한다.
모두 합성 데이터다.
"""
import os
import time

import openpyxl
import pytest
from PyQt5.QtWidgets import QApplication, QMessageBox

from excelmerge.constants import DIR_A2B, DIR_B2A
from excelmerge.loaders import clear_values_cache, load_values_any


def _xlsx(path, rows):
    wb = openpyxl.Workbook()
    for r in rows:
        wb.active.append(r)
    wb.save(str(path))
    return str(path)


def _wait(pred, timeout=20.0):
    app = QApplication.instance()
    end = time.time() + timeout
    while time.time() < end:
        app.processEvents()
        if pred():
            return True
        time.sleep(0.01)
    return bool(pred())


def _values(path):
    clear_values_cache()
    return load_values_any(path)


def _compared(view):
    return bool(view._diff_matrix) and view.status.currentMessage().startswith("비교 완료")


@pytest.fixture
def dialogs(monkeypatch):
    seen = []
    from excelmerge import diff_view as dv_mod
    from excelmerge import folder_view as fv_mod
    for kind in ("information", "warning", "critical"):
        monkeypatch.setattr(dv_mod.QMessageBox, kind,
                            staticmethod(lambda *a, _k=kind, **k: seen.append((_k, a[1], a[2]))))
    monkeypatch.setattr(fv_mod.QMessageBox, "question",
                        staticmethod(lambda *a, **k: QMessageBox.Yes))
    return seen


@pytest.fixture
def win(qapp, dialogs):
    from excelmerge.main_window import MainWindow
    w = MainWindow()
    w.show()
    yield w
    for v in [w.tabs.widget(i) for i in range(w.tabs.count())]:
        if hasattr(v, "_staged"):
            v._staged.clear()                    # 닫을 때 확인 창이 뜨지 않게
            getattr(v, "_sheet_cache", {}).clear()
    w.close()
    w.deleteLater()
    qapp.processEvents()


def _row_of(view, key):
    for r, row in enumerate(view._diff_matrix):
        if row[0][1] == key or row[0][2] == key:
            return r
    raise AssertionError(key)


def _bump_mtime(path):
    st = os.stat(path)
    os.utime(path, ns=(st.st_atime_ns, st.st_mtime_ns + 2_000_000_000))


def test_save_refuses_a_file_changed_after_the_compare(win, tmp_path, dialogs):
    a = _xlsx(tmp_path / "a.xlsx", [["ID", "Val"], [1, 10], [2, 20], [3, 30]])
    b = _xlsx(tmp_path / "b.xlsx", [["ID", "Val"], [1, 10], [2, 20], [3, 333]])
    view = win.open_file_compare(a, b)
    assert _wait(lambda: _compared(view))
    r3 = _row_of(view, "3")
    view._staged[(r3, 1)] = DIR_A2B
    # 화면 밖에서 B 맨 위(머리글 아래)에 행을 끼운다
    wb = openpyxl.load_workbook(b)
    wb.active.insert_rows(2)
    wb.active["A2"], wb.active["B2"] = 0, 0
    wb.save(b)
    _bump_mtime(b)
    before = _values(b)
    view._save_staged("b")
    assert not view._saving_now()
    assert _values(b) == before, "바뀐 파일에 옛 행 번호로 썼다"
    assert any(k == "warning" and "외부에서 변경되어" in t for k, _ti, t in dialogs), dialogs
    assert "외부에서 변경되었습니다" in view.status.currentMessage()
    assert view._staged, "막았을 뿐 준비는 그대로여야 한다"


def test_consecutive_saves_by_the_app_are_not_blocked(win, tmp_path, dialogs):
    a = _xlsx(tmp_path / "a.xlsx", [["ID", "V"], ["1", "x1"], ["2", "x2"]])
    b = _xlsx(tmp_path / "b.xlsx", [["ID", "V"], ["1", "y1"], ["2", "y2"]])
    view = win.open_file_compare(a, b)
    assert _wait(lambda: _compared(view))
    for key in ("1", "2"):
        view._staged[(_row_of(view, key), 1)] = DIR_A2B
        view._set_save_btn_state()
        view._save_staged("b")
        assert _wait(lambda: not view._saving_now() and view._post_save_carry is None
                     and _compared(view)), view.status.currentMessage()
    assert _values(b) == [["ID", "V"], ["1", "x1"], ["2", "x2"]]
    assert not any(k == "warning" for k, _t, _x in dialogs), dialogs


def test_save_after_f5_works_again(win, tmp_path, dialogs):
    a = _xlsx(tmp_path / "a.xlsx", [["ID", "V"], ["1", "new"]])
    b = _xlsx(tmp_path / "b.xlsx", [["ID", "V"], ["1", "old"]])
    view = win.open_file_compare(a, b)
    assert _wait(lambda: _compared(view))
    _bump_mtime(b)
    view._run_refresh()
    assert _wait(lambda: _compared(view))
    view._staged[(_row_of(view, "1"), 1)] = DIR_A2B
    view._save_staged("b")
    assert _wait(lambda: not view._saving_now() and _compared(view))
    assert _values(b) == [["ID", "V"], ["1", "new"]]


# ── 폴더 병합 · 파일 탭 ───────────────────────────────────────────────────────

@pytest.fixture
def folders(tmp_path):
    fa, fb = tmp_path / "A", tmp_path / "B"
    fa.mkdir()
    fb.mkdir()
    _xlsx(fa / "r.xlsx", [["ID", "V"], ["1", "a"], ["2", "new"], ["3", "c"], ["4", "d"]])
    _xlsx(fb / "r.xlsx", [["ID", "V"], ["1", "a"], ["3", "c-old"], ["4", "d"]])
    _xlsx(fa / "s.xlsx", [["ID", "V"], ["1", "x"]])
    _xlsx(fb / "s.xlsx", [["ID", "V"], ["1", "y"]])
    return str(fa), str(fb)


def _folder_and_file(win, folders, name="r.xlsx"):
    fv = win.open_folder_compare(*folders)
    assert _wait(lambda: bool(fv._entries) and fv.status.currentMessage().startswith("폴더 비교 완료"))
    eidx = next(i for i, e in enumerate(fv._entries) if e.rel_path == name)
    fv.open_file_pair.emit(fv._entries[eidx].path_a, fv._entries[eidx].path_b, name)
    view = win.tabs.currentWidget()
    assert _wait(lambda: _compared(view))
    return fv, view, eidx


def _folder_staged(fv):
    """{파일: 방향} — 준비는 목록 순번이 아니라 경로로 기억한다(v238)."""
    return {st.rel_path: st.direction for st in fv._staged_files.values()}


def _folder_merge(win, fv, eidx):
    win.tabs.setCurrentWidget(fv)
    fv._stage_files([eidx], DIR_A2B)
    fv._merge_execute("b")
    rel = fv._entries[eidx].rel_path
    assert _wait(lambda: any(e.rel_path == rel and e.status == "same" for e in fv._entries)), \
        fv.status.currentMessage()


def _scanning(fv):
    w = fv._scan_worker
    try:
        return w is not None and w.isRunning()
    except RuntimeError:
        return False


def test_folder_merge_refreshes_an_open_file_tab_without_staged_cells(win, folders):
    fv, view, eidx = _folder_and_file(win, folders)
    assert view._count_changed() > 0
    _folder_merge(win, fv, eidx)
    win.tabs.setCurrentWidget(view)
    assert _wait(lambda: _compared(view) and view._count_changed() == 0), view.status.currentMessage()


def test_folder_merge_keeps_staged_cells_but_blocks_the_save(win, folders, dialogs):
    fv, view, eidx = _folder_and_file(win, folders)
    view._staged[(_row_of(view, "3"), 1)] = DIR_A2B
    b = view.panel_b.get_path()
    _folder_merge(win, fv, eidx)
    after_merge = _values(b)
    win.tabs.setCurrentWidget(view)
    QApplication.instance().processEvents()
    assert view._staged, "준비가 있는데 마음대로 다시 비교해 준비를 버렸다"
    assert "외부에서 변경되었습니다" in view.status.currentMessage(), view.status.currentMessage()
    # 숨은 폴더 탭의 다시 스캔(2단계 정밀 확인)이 끝나도 이 탭의 안내를 덮지 않는다 — 예전엔 늦게 온
    # 폴더 요약이 안내를 덮어 이 시험이 가끔 실패했다(검수 보완 3회차 F2). 2단계가 끝날 때까지 기다려
    # 경쟁을 매번 재현한다.
    assert _wait(lambda: not _scanning(fv))
    for _ in range(5):
        QApplication.instance().processEvents()
    assert "외부에서 변경되었습니다" in view.status.currentMessage(), view.status.currentMessage()
    view._save_staged("b")
    assert _values(b) == after_merge, "폴더 병합으로 바뀐 파일에 옛 좌표로 썼다"
    assert any("외부에서 변경되어" in t for _k, _ti, t in dialogs)


def test_saving_in_a_file_tab_updates_the_folder_list(win, folders):
    fv, view, eidx = _folder_and_file(win, folders, "s.xlsx")
    assert fv._entries[eidx].status != "same"
    view._staged[(_row_of(view, "1"), 1)] = DIR_A2B
    view._save_staged("b")
    assert _wait(lambda: not view._saving_now() and _compared(view))
    win.tabs.setCurrentWidget(fv)
    rel = {e.rel_path: e for e in fv._entries}
    assert _wait(lambda: {e.rel_path: e for e in fv._entries}["s.xlsx"].status == "same"), \
        [(e.rel_path, e.status) for e in fv._entries]
    assert rel  # 목록이 있다


# ── 검수 보완 F2 ──────────────────────────────────────────────────────────────

def test_file_save_keeps_the_folder_staged_color_after_the_refine_pass(win, folders):
    """파일 탭 저장 뒤 폴더 탭이 다시 판정할 때 2단계(값 정밀 확인)가 트리를 다시 그려도 다른 파일의 병합
    준비(주황)가 남는다 — 예전엔 노랑으로 덮여, 보이지 않는 준비 파일까지 병합 버튼이 덮어썼다."""
    from excelmerge.folder_view import DIFF_COLORS
    fv, view, eidx_s = _folder_and_file(win, folders, "s.xlsx")
    eidx_r = next(i for i, e in enumerate(fv._entries) if e.rel_path == "r.xlsx")
    fv._stage_files([eidx_r], DIR_A2B)
    view._staged[(_row_of(view, "1"), 1)] = DIR_A2B
    view._save_staged("b")
    assert _wait(lambda: not view._saving_now() and _compared(view))
    win.tabs.setCurrentWidget(fv)

    def settled():
        w = fv._scan_worker
        try:
            running = w is not None and w.isRunning()
        except RuntimeError:
            running = False
        return (not running and
                {e.rel_path: e.status for e in fv._entries}.get("s.xlsx") == "same")
    assert _wait(settled), [(e.rel_path, e.status) for e in fv._entries]
    for _ in range(5):
        QApplication.instance().processEvents()
    r = next(i for i, e in enumerate(fv._entries) if e.rel_path == "r.xlsx")
    assert _folder_staged(fv) == {"r.xlsx": DIR_A2B}
    ia, ib = fv._pair_for_entry(r)
    want = DIFF_COLORS["staged"].name()
    assert ia.background(0).color().name() == want and ib.background(0).color().name() == want, \
        "준비는 살아 있는데 주황 표시가 사라졌다"


def test_save_refuses_when_the_source_file_changed_after_the_compare(win, tmp_path, dialogs):
    """값을 가져올 쪽(소스)이 밖에서 바뀌어도 막는다 — 소스 칸의 종류·서식을 비교 때 행 번호로 읽기 때문에,
    소스에 행이 끼면 숫자 30 이 다른 행의 글자 종류로 조용히 '30' 이 됐다."""
    a = _xlsx(tmp_path / "a.xlsx", [["ID", "Val"], [1, 10], [2, "n/a"], [3, 30], [4, 40]])
    b = _xlsx(tmp_path / "b.xlsx", [["ID", "Val"], [1, 10], [2, "n/a"], [3, 333], [4, 40]])
    view = win.open_file_compare(a, b)
    assert _wait(lambda: _compared(view))
    view._staged[(_row_of(view, "3"), 1)] = DIR_A2B
    wb = openpyxl.load_workbook(a)
    wb.active.insert_rows(2)
    wb.active["A2"], wb.active["B2"] = 0, 0
    wb.save(a)
    _bump_mtime(a)
    before = _values(b)
    view._save_staged("b")
    assert not view._saving_now()
    assert _values(b) == before
    assert any(k == "warning" and "값을 가져올 파일" in t for k, _ti, t in dialogs), dialogs
    assert view._staged


def test_saving_one_tab_rechecks_another_tab_with_the_same_file(win, tmp_path, dialogs):
    """같은 파일을 연 다른 파일 탭 — 준비가 없으면 다시 볼 때 다시 비교하고, 있으면 준비를 두고 안내한다."""
    a = _xlsx(tmp_path / "a.xlsx", [["ID", "V"], ["1", "x"], ["3", "30"]])
    c = _xlsx(tmp_path / "c.xlsx", [["ID", "V"], ["1", "z"], ["3", "333"]])
    b = _xlsx(tmp_path / "b.xlsx", [["ID", "V"], ["1", "y"], ["3", "333"]])
    v1 = win.open_file_compare(a, b)
    assert _wait(lambda: _compared(v1))
    v2 = win.open_file_compare(c, b)
    assert _wait(lambda: _compared(v2))
    v3 = win.open_file_compare(b, a)
    assert _wait(lambda: _compared(v3))
    v3._staged[(_row_of(v3, "1"), 1)] = DIR_A2B          # 준비가 있는 탭
    win.tabs.setCurrentWidget(v1)
    v1._staged[(_row_of(v1, "3"), 1)] = DIR_A2B
    v1._save_staged("b")
    assert _wait(lambda: not v1._saving_now() and v1._post_save_carry is None and _compared(v1))
    win.tabs.setCurrentWidget(v2)

    def b_val_of_3():
        if not _compared(v2):
            return None
        return v2._diff_matrix[_row_of(v2, "3")][1][2]
    assert _wait(lambda: b_val_of_3() == "30"), "같은 파일을 연 다른 탭이 낡은 값을 보여 준다"
    win.tabs.setCurrentWidget(v3)
    QApplication.instance().processEvents()
    assert v3._staged, "준비가 있는 탭을 마음대로 다시 비교했다"
    assert "외부에서 변경되었습니다" in v3.status.currentMessage(), v3.status.currentMessage()


def test_staged_folder_file_stays_visible_after_file_save_makes_it_same(win, folders):
    """폴더에서 병합 준비(주황)한 파일을 파일 탭에서 저장해 값이 같아져도 '변경점만 보기'에 숨기지 않는다.
    예전엔 숨은 채 준비와 병합 버튼이 살아 있어, 다른 파일만 보고 병합을 누르면 보이지 않는 파일을 통째로
    덮어썼다(검수 보완 2회차 F2)."""
    fv, view, eidx_s = _folder_and_file(win, folders, "s.xlsx")
    assert fv._diff_only
    fv._stage_files([eidx_s], DIR_A2B)
    view._staged[(_row_of(view, "1"), 1)] = DIR_A2B
    view._save_staged("b")
    assert _wait(lambda: not view._saving_now() and _compared(view))
    win.tabs.setCurrentWidget(fv)

    def settled():
        w = fv._scan_worker
        try:
            running = w is not None and w.isRunning()
        except RuntimeError:
            running = False
        return (not running and
                {e.rel_path: e.status for e in fv._entries}.get("s.xlsx") == "same")
    assert _wait(settled), [(e.rel_path, e.status) for e in fv._entries]
    for _ in range(5):
        QApplication.instance().processEvents()
    s = next(i for i, e in enumerate(fv._entries) if e.rel_path == "s.xlsx")
    assert _folder_staged(fv) == {"s.xlsx": DIR_A2B}
    ia, ib = fv._pair_for_entry(s)
    assert not ia.isHidden() and not ib.isHidden(), "준비된 파일이 '변경점만 보기'에 가려졌다"


# ── 검수 보완 3회차 F2 ────────────────────────────────────────────────────────

def test_hidden_folder_tab_messages_do_not_overwrite_the_file_tab_note(win, folders, dialogs):
    """숨은 폴더 탭의 늦은 스캔 문구(2단계 진행 · 요약)는 공유 상태바를 덮지 않고, 폴더 탭을 다시 볼 때
    띄운다(검수 보완 3회차 F2)."""
    fv, view, eidx = _folder_and_file(win, folders)
    view._staged[(_row_of(view, "3"), 1)] = DIR_A2B
    _folder_merge(win, fv, eidx)
    win.tabs.setCurrentWidget(view)
    QApplication.instance().processEvents()
    note = view.status.currentMessage()
    assert "외부에서 변경되었습니다" in note, note
    fv._on_refine_progress(1, 2)           # 숨은 탭에 2단계 문구가 늦게 온다
    fv._on_scan_refined([], fv._scan_token)
    assert view.status.currentMessage() == note
    win.tabs.setCurrentWidget(fv)
    QApplication.instance().processEvents()
    assert fv.status.currentMessage().startswith("폴더 비교 완료"), fv.status.currentMessage()


def _settle(fv, rel, status="same"):
    assert _wait(lambda: not _scanning(fv) and
                 {e.rel_path: e.status for e in fv._entries}.get(rel) == status), \
        [(e.rel_path, e.status) for e in fv._entries]
    for _ in range(5):
        QApplication.instance().processEvents()


def test_staged_folder_file_stays_visible_when_it_becomes_byte_identical(win, folders):
    """폴더에서 준비한 파일이 밖에서 저장돼 A 와 바이트까지 같아져도(1단계가 바로 '동일') '변경점만
    보기'에 숨기지 않는다 — 예전엔 준비를 되살리기 전에 거른 트리가 그대로 남아 숨었다(검수 보완
    3회차 F2)."""
    import shutil
    fa, fb = folders
    fv = win.open_folder_compare(fa, fb)
    assert _wait(lambda: bool(fv._entries) and not _scanning(fv))
    assert fv._diff_only
    s = next(i for i, e in enumerate(fv._entries) if e.rel_path == "s.xlsx")
    fv._stage_files([s], DIR_A2B)
    shutil.copyfile(os.path.join(fa, "s.xlsx"), os.path.join(fb, "s.xlsx"))
    _bump_mtime(os.path.join(fb, "s.xlsx"))
    assert fv.note_file_changed(os.path.join(fb, "s.xlsx"))
    _settle(fv, "s.xlsx")
    s = next(i for i, e in enumerate(fv._entries) if e.rel_path == "s.xlsx")
    assert _folder_staged(fv) == {"s.xlsx": DIR_A2B}
    ia, ib = fv._pair_for_entry(s)
    assert not ia.isHidden() and not ib.isHidden(), "준비된 파일이 '변경점만 보기'에 가려졌다"


def test_remaining_staged_file_stays_visible_after_folder_merge(win, folders):
    """폴더 병합 뒤 되살린 반대 방향 준비 파일도 '동일'이면 숨기지 않는다(같은 경로, 검수 보완 3회차 F2)."""
    import shutil
    fa, fb = folders
    shutil.copyfile(os.path.join(fa, "s.xlsx"), os.path.join(fb, "s.xlsx"))
    fv = win.open_folder_compare(fa, fb)
    assert _wait(lambda: bool(fv._entries) and not _scanning(fv))
    idx = {e.rel_path: i for i, e in enumerate(fv._entries)}
    assert fv._entries[idx["s.xlsx"]].status == "same"
    fv._stage_files([idx["r.xlsx"]], DIR_A2B)
    fv._stage_files([idx["s.xlsx"]], DIR_B2A)
    fv._merge_execute("b")
    _settle(fv, "r.xlsx")
    s = next(i for i, e in enumerate(fv._entries) if e.rel_path == "s.xlsx")
    assert _folder_staged(fv) == {"s.xlsx": DIR_B2A}
    ia, ib = fv._pair_for_entry(s)
    assert not ia.isHidden() and not ib.isHidden(), "남은 준비 파일이 '변경점만 보기'에 가려졌다"
