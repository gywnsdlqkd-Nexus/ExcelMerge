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

from excelmerge.constants import DIR_A2B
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
    assert any(k == "warning" and "화면 밖에서 바뀌었습니다" in t for k, _ti, t in dialogs), dialogs
    assert "다시 비교" in view.status.currentMessage()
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
    assert _wait(lambda: bool(fv._entries) and fv.status.currentMessage().startswith("폴더 비교 —"))
    eidx = next(i for i, e in enumerate(fv._entries) if e.rel_path == name)
    fv.open_file_pair.emit(fv._entries[eidx].path_a, fv._entries[eidx].path_b, name)
    view = win.tabs.currentWidget()
    assert _wait(lambda: _compared(view))
    return fv, view, eidx


def _folder_merge(win, fv, eidx):
    win.tabs.setCurrentWidget(fv)
    fv._staged_files = {eidx: DIR_A2B}
    fv._merge_execute("b")
    rel = fv._entries[eidx].rel_path
    assert _wait(lambda: any(e.rel_path == rel and e.status == "same" for e in fv._entries)), \
        fv.status.currentMessage()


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
    assert "다시 비교가 필요" in view.status.currentMessage(), view.status.currentMessage()
    view._save_staged("b")
    assert _values(b) == after_merge, "폴더 병합으로 바뀐 파일에 옛 좌표로 썼다"
    assert any("화면 밖에서 바뀌었습니다" in t for _k, _ti, t in dialogs)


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
