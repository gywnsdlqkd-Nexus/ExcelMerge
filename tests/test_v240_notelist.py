# -*- coding: utf-8 -*-
"""v240 — 목록에 보이는 값 외 차이: 시트 탭의 색 · 툴팁과 폴더 비교의 '값 외 차이' 상태. 합성 데이터만 쓴다."""
import os
import threading
import time
import zipfile

import pytest
from PyQt5.QtCore import QThread
from PyQt5.QtWidgets import QApplication

from excelmerge import folder_compare as fc
from excelmerge import value_notes as vn
from excelmerge.constants import DIR_A2B
from excelmerge.folder_view import _ROLE_ENTRY
from excelmerge.theme import DIFF_COLORS, FOLDER_STATUS_COLORS
from test_v240_nav import _key, _wait, win  # noqa: F401  win 은 fixture
from test_v240_notes import CODE, F, _book, _project
from test_v240_noteview import _mixed, _ready, _rooms


def _tips(v):
    return [v.sheet_tabs.tabToolTip(i).split("\n") for i in range(v.sheet_tabs.count())]


def _listed(v):
    return lambda: _ready(v)() and v._sheet_check == "done" and v._sheet_notes_worker is None


# ── 시트 탭 ──────────────────────────────────────────────────────────────────

def _texts():
    """값은 같고 글자로 저장된 수가 있는 표."""
    out = _rooms()
    out[2][1] = str(out[2][1])
    return out


def test_sheet_tabs(win, tmp_path):  # noqa: F811
    a = {"Plan": _rooms(), "Tax": _rooms(), "Kinds": _rooms(), "Same": _rooms(), "New": _rooms()}
    b = {"Plan": _rooms(), "Tax": _mixed((3,)), "Kinds": _texts(), "Same": _rooms(), "New": _mixed((3,), Z6=5)}
    v = win.open_file_compare(_book(str(tmp_path / "a.xlsx"), a), _book(str(tmp_path / "b.xlsx"), b))
    assert _wait(_listed(v))
    assert v.sheet_tabs.changed_indices() == {4} and v.sheet_tabs.noted_indices() == {1, 2}
    tips = _tips(v)
    assert tips[1][0] == "값 외 차이: 수식" and tips[2][0] == "값 외 차이: 값 종류"
    assert not any("값 외 차이" in line for i in (0, 3, 4) for line in tips[i])
    QApplication.processEvents()
    img = v.sheet_tabs.grab().toImage()
    ratio = img.devicePixelRatio()
    def corner(i):
        r = v.sheet_tabs.tabRect(i)
        return img.pixelColor(int((r.left() + 5) * ratio), int((r.center().y()) * ratio)).getRgb()[:3]
    noted, changed, plain = corner(2), corner(4), corner(3)
    assert len({noted, changed, plain}) == 3 and noted == corner(1), "세 가지를 색으로 가릴 수 있다"

    _key(v, "Alt+PgDown")
    assert v._current_sheet == "New", "시트 이동은 변경된 시트로만 간다"
    assert _wait(_ready(v))
    assert v.sheet_tabs.noted_indices() == {1, 2}, "시트를 옮겨도 남는다"
    v.sheet_tabs.setCurrentIndex(1)
    assert _wait(_ready(v)) and _tips(v)[1][1] == "값 외 차이: 수식", "열어 본 시트는 변경 개수가 먼저다"

    v.load_pair(str(tmp_path / "a.xlsx"), str(tmp_path / "a.xlsx"))
    assert v.sheet_tabs.noted_indices() == set() and v._sheet_notes == {}
    assert _wait(_listed(v)) and v.sheet_tabs.noted_indices() == set()


def test_three_file_sheet_tabs(win, tmp_path):  # noqa: F811
    base = {"Plan": _rooms(), "Tax": _rooms(), "Kinds": _rooms(), "New": _rooms()}
    left, right = dict(base, Tax=_mixed((3,)), Kinds=_texts()), dict(base, Kinds=_mixed((4,)), New=_rooms(Z6=5))
    v = win.open_merge3(*(_book(str(tmp_path / n), s) for n, s in (("l.xlsx", left), ("m.xlsx", base), ("r.xlsx", right))))
    assert _wait(_listed(v))
    assert v.sheet_tabs.changed_indices() == {3} and v.sheet_tabs.noted_indices() == {1, 2}
    assert [t[0] for t in _tips(v)[1:3]] == ["값 외 차이: 수식", "값 외 차이: 수식 · 값 종류"]


def test_late_sheet_answers_are_dropped(win, tmp_path, monkeypatch):  # noqa: F811
    go, real, stopped = threading.Event(), vn.check_sheets, []

    def held(*args):
        while not go.wait(0.005):
            if args[-1]():
                stopped.append(args)
                raise vn.Stopped
        return real(*args)
    monkeypatch.setattr(vn, "check_sheets", held)
    a, b = {"Plan": _rooms(), "Tax": _rooms()}, {"Plan": _rooms(), "Tax": _mixed((3,))}
    v = win.open_file_compare(_book(str(tmp_path / "a.xlsx"), a), _book(str(tmp_path / "b.xlsx"), b))
    assert _wait(lambda: v._sheet_notes_worker is not None)
    old = v._sheet_notes_worker
    v.sheet_tabs.setCurrentIndex(1)
    assert _wait(_ready(v)) and v._sheet_notes_worker is old and not stopped, "시트를 옮겨도 이어서 확인한다"
    v.load_pair(str(tmp_path / "a.xlsx"), _book(str(tmp_path / "c.xlsx"), a))
    assert v._sheet_notes_worker is not old and _wait(lambda: stopped)
    go.set()
    assert _wait(_listed(v)) and v.sheet_tabs.noted_indices() == set()


def test_check_sheets_skips_large_sheets_and_changed_references(tmp_path, monkeypatch):
    def book(name, last, extra):
        return _book(tmp_path / name, {"Sum": [["x"], [F("SUM(Log!$A$1:$A$%d)" % last, 1)]], "Log": [[1]], "Big": extra})
    a = book("a.xlsx", 5, [[F("1+1", 2)]])
    b = book("b.xlsx", 6, [[F("2*1", 2)]])
    run = lambda changed: vn.check_sheets((a, b), ["Sum", "Big"], changed, 0, lambda: False)  # noqa: E731
    assert run(set()) == {"Sum": (vn.FORMULA,), "Big": (vn.FORMULA,)}
    assert run({"Log"}) == {"Big": (vn.FORMULA,)}, "행이 늘어난 시트를 가리키는 범위는 함께 바뀐 것이다"
    monkeypatch.setattr(vn, "MAX_SHEET", 10)
    assert run(set()) == {}


# ── 폴더 비교 ────────────────────────────────────────────────────────────────

@pytest.fixture(autouse=True)
def fresh_pairs():
    fc._pair_equal_cache.clear()
    fc._pair_notes_cache.clear()


def _folders(tmp_path):
    """a_same 재저장만 · b_formula 값 외 차이 · c_changed 변경 · d_new A에만 · e.json 값 종류."""
    a, b = tmp_path / "north", tmp_path / "south"
    for root, tax, price in ((a, _rooms(), {}), (b, _mixed((3,)), {"Z6": 5})):
        root.mkdir()
        _book(str(root / "a_same.xlsx"), {"Plan": _rooms()})
        _book(str(root / "b_formula.xlsx"), {"Plan": tax})
        _book(str(root / "c_changed.xlsx"), {"Plan": _rooms(**price)})
    _book(str(a / "d_new.xlsx"), {"Plan": _rooms()})
    _resave(b / "a_same.xlsx")
    (a / "e.json").write_text('[{"id": 1, "size": 40}]', encoding="utf-8")
    (b / "e.json").write_text('[{"id": 1, "size": "40"}]', encoding="utf-8")
    return str(a), str(b)


def _resave(path):
    """내용은 그대로 두고 바이트만 바꾼다."""
    with zipfile.ZipFile(path) as z:
        parts = [(n, z.read(n)) for n in z.namelist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_STORED) as z:
        for n, data in parts:
            z.writestr(n, data)


WANT = {"a_same.xlsx": fc.SAME, "b_formula.xlsx": fc.VALUES_SAME, "c_changed.xlsx": fc.MODIFIED,
        "d_new.xlsx": fc.ONLY_A, "e.json": fc.VALUES_SAME}


def test_both_scan_routes_agree(tmp_path, monkeypatch):
    a, b = _folders(tmp_path)
    entries = fc.compare_folders(a, b, deep=False)
    assert all(not e.notes for e in entries)
    fixed = fc.refine_modified(entries)
    assert sorted(entries[i].rel_path for i in fixed) == ["a_same.xlsx", "b_formula.xlsx", "e.json"]
    assert all(not e.notes for e in entries) and not fc._pair_notes_cache, "값의 판정이 먼저 끝난다"
    seen = []
    got = {entries[i].rel_path: notes for i, notes in fc.pair_differences(entries, fixed, lambda *p: seen.append(p))}
    assert got == {"b_formula.xlsx": (vn.FORMULA,), "e.json": (vn.KIND,)} and seen == [(0, 3), (1, 3), (2, 3), (3, 3)]
    monkeypatch.setattr(vn, "file_differences", lambda *_a: pytest.fail("이미 확인한 쌍을 다시 읽었다"))
    deep = fc.compare_folders(a, b)
    assert {e.rel_path: e.status for e in deep} == WANT
    assert fc.summarize(deep) == {fc.SAME: 1, fc.VALUES_SAME: 2, fc.MODIFIED: 1, fc.ONLY_A: 1, fc.ONLY_B: 0}


def test_a_failed_or_stopped_check_is_not_a_difference_and_is_not_remembered(tmp_path, monkeypatch):
    a, b = _folders(tmp_path)
    entries = fc.compare_folders(a, b, deep=False)
    assert fc.refine_modified(entries, stop=lambda: True) == [] and not fc._pair_equal_cache
    fixed = fc.refine_modified(entries)
    found = lambda **k: [entries[i].rel_path for i, _n in fc.pair_differences(entries, fixed, **k)]  # noqa: E731
    assert found(stop=lambda: True) == [] and not fc._pair_notes_cache

    def broken(*_a):
        raise OSError("disk")
    with monkeypatch.context() as m:
        m.setattr(vn, "file_differences", broken)
        assert found() == [] and not fc._pair_notes_cache
    assert found() == ["b_formula.xlsx", "e.json"]


def test_unreadable_pairs_are_not_checked(tmp_path, monkeypatch):
    a, b = _folders(tmp_path)
    entries = fc.compare_folders(a, b, deep=False)
    for e in entries:
        e.error = "다른 프로그램이 사용 중입니다."
    monkeypatch.setattr(vn, "file_differences", lambda *_a: pytest.fail("읽지 못한 쌍을 확인했다"))
    assert fc.refine_modified(entries) == []


def _name(v, item):
    return v._entries[item.data(0, _ROLE_ENTRY)].rel_path


def _row(v, rel):
    return next(pair for pair in v._pairs if _name(v, pair[0]) == rel)


def _visible(v):
    return [_name(v, ia) for ia, _ib in v._pairs if not ia.isHidden()]


def _scanned(v):
    return lambda: v.status.currentMessage().startswith("폴더 비교 완료") and v._entries and not v.findChildren(QThread)


def _open_folders(win, a, b):  # noqa: F811
    win.open_folder_compare(a, b)
    v = win.tabs.currentWidget()
    assert _wait(_scanned(v))
    return v


def test_folder_list(win, tmp_path):  # noqa: F811
    v = _open_folders(win, *_folders(tmp_path))
    assert v.status.currentMessage() == (
        "폴더 비교 완료: 동일 1 · 값 외 차이 2 · 변경 1 · A에만 있음 1 · B에만 있음 0  (전체 파일 5개)")
    assert {e.rel_path: e.status for e in v._entries} == WANT
    for item, root in zip(_row(v, "b_formula.xlsx"), ("north", "south")):
        assert item.background(0).color() == FOLDER_STATUS_COLORS["values_same"] == DIFF_COLORS["noted"]
        assert item.toolTip(0) == str(tmp_path / root / "b_formula.xlsx") + "\n값 외 차이: 수식"
    assert _row(v, "e.json")[0].toolTip(0).endswith("\n값 외 차이: 값 종류")
    assert "\n" not in _row(v, "a_same.xlsx")[0].toolTip(0)
    v.diff_only_btn.setChecked(True)
    assert _visible(v) == ["b_formula.xlsx", "c_changed.xlsx", "d_new.xlsx", "e.json"]
    v.tree_a.setCurrentItem(_row(v, "a_same.xlsx")[0])
    seen = []
    for _ in range(4):
        v._goto_change(1)
        seen.append(_name(v, v.tree_a.currentItem()))
    assert seen == _visible(v)


def test_folder_macros(win, tmp_path):  # noqa: F811
    for root, code in (("north", CODE), ("south", CODE.replace("Fertig", "Bereit"))):
        (tmp_path / root).mkdir()
        _book(str(tmp_path / root / "tool.xlsm"), {"Plan": _rooms()}, _project({"Module1": code}))
    v = _open_folders(win, str(tmp_path / "north"), str(tmp_path / "south"))
    assert v._entries[0].status == fc.VALUES_SAME
    assert _row(v, "tool.xlsm")[1].toolTip(0).endswith("\n값 외 차이: 매크로")


def test_folder_without_notes_says_nothing_about_them(win, tmp_path):  # noqa: F811
    a, b = _folders(tmp_path)
    for name in ("b_formula.xlsx", "e.json"):
        for root in (a, b):
            os.replace(os.path.join(root, name), str(tmp_path / (os.path.basename(root) + name)))
    v = _open_folders(win, a, b)
    assert "값 외 차이" not in v.status.currentMessage()


def test_folder_merge_makes_the_pair_the_same(win, tmp_path):  # noqa: F811
    a, b = _folders(tmp_path)
    v = _open_folders(win, a, b)
    i = next(i for i, e in enumerate(v._entries) if e.rel_path == "b_formula.xlsx")
    v._stage_files([i], DIR_A2B)
    assert _row(v, "b_formula.xlsx")[1].background(0).color() == DIFF_COLORS["staged"]
    v._merge_execute("b")
    assert _wait(lambda: not v._merging and {e.rel_path: e.status for e in v._entries}["b_formula.xlsx"] == fc.SAME
                 and _scanned(v)())
    with open(os.path.join(a, "b_formula.xlsx"), "rb") as fa, open(os.path.join(b, "b_formula.xlsx"), "rb") as fb:
        assert fa.read() == fb.read()
    item = _row(v, "b_formula.xlsx")[1]
    assert item.background(0).color() == DIFF_COLORS["merged"] and "\n" not in item.toolTip(0)
    assert "값 외 차이 1 · " in v.status.currentMessage()


def _slow(monkeypatch, held=lambda _name: True):
    """값 외 차이의 확인을 붙잡아 둔다 → (풀어 주는 Event, 확인한 파일 이름들, 그만둔 파일 이름들)."""
    go, real, begun, stopped = threading.Event(), vn.file_differences, [], []

    def check(a, b, stop):
        name = os.path.basename(a)
        begun.append(name)
        while held(name) and not go.wait(0.005):
            if stop():
                stopped.append(name)
                raise vn.Stopped
        return real(a, b, stop)
    monkeypatch.setattr(vn, "file_differences", check)
    return go, begun, stopped


def test_equal_values_are_shown_before_the_differences_are_checked(win, tmp_path, monkeypatch):  # noqa: F811
    go, _begun, _stopped = _slow(monkeypatch, lambda name: name == "e.json")
    win.open_folder_compare(*_folders(tmp_path))
    v = win.tabs.currentWidget()
    states = lambda: {e.rel_path: e.status for e in v._entries}  # noqa: E731
    assert _wait(lambda: states().get("b_formula.xlsx") == fc.VALUES_SAME)
    assert states() == dict(WANT, **{"e.json": fc.SAME}), "확인이 남은 파일도 변경으로 보이지 않는다"
    assert v.status.currentMessage().startswith("값 외 차이를 확인하는 중... ")
    v.diff_only_btn.setChecked(True)
    v.tree_a.setCurrentItem(_row(v, "c_changed.xlsx")[0])
    item = v.tree_a.currentItem()
    assert _visible(v) == ["b_formula.xlsx", "c_changed.xlsx", "d_new.xlsx"]
    go.set()
    assert _wait(_scanned(v)) and states() == WANT
    assert v.tree_a.currentItem() is item, "목록을 다시 만들지 않는다"
    assert _visible(v) == ["b_formula.xlsx", "c_changed.xlsx", "d_new.xlsx", "e.json"]


def test_messages_shown_meanwhile_stay(win, tmp_path, monkeypatch):  # noqa: F811
    go, _begun, _stopped = _slow(monkeypatch, lambda name: name == "e.json")
    win.open_folder_compare(*_folders(tmp_path))
    v = win.tabs.currentWidget()
    assert _wait(lambda: v.status.currentMessage().startswith("값 외 차이를 확인하는 중... "))
    v._say("병합 준비 1개")
    go.set()
    assert _wait(lambda: not v.findChildren(QThread)) and v.status.currentMessage() == "병합 준비 1개"


def test_moving_meanwhile_says_that_the_check_goes_on(win, tmp_path, monkeypatch):  # noqa: F811
    a, b = str(tmp_path / "north"), str(tmp_path / "south")
    for root, tax in ((a, "*2"), (b, "+B{r}")):
        os.mkdir(root)
        _book(os.path.join(root, "f.xlsx"), {"Plan": _rooms(tax)})
    go, _begun, _stopped = _slow(monkeypatch)
    win.open_folder_compare(a, b)
    v = win.tabs.currentWidget()
    assert _wait(lambda: v.status.currentMessage().startswith("값 외 차이를 확인하는 중... "))
    v._goto_change(1)
    assert v.status.currentMessage() == "변경된 파일이 없습니다. 값 외 차이를 확인하는 중입니다."
    go.set()
    assert _wait(_scanned(v)) and "값 외 차이 1 · " in v.status.currentMessage()


def test_the_bar_shows_the_copy_while_copying(win, tmp_path):  # noqa: F811
    v = _open_folders(win, *_folders(tmp_path))
    v._merging = True
    v._say("B 폴더로 복사하는 중...")
    v._progress(1, 3)
    v._on_note_progress(2, 6)
    assert v.status.progress == (1, 3)
    v._on_note_progress(6, 6)
    assert v.status.progress == (1, 3) and v.status.currentMessage() == "B 폴더로 복사하는 중..."
    v._merging = False


def test_closing_and_refreshing_do_not_wait_for_the_check(win, tmp_path, monkeypatch):  # noqa: F811
    go, begun, stopped = _slow(monkeypatch)
    win.open_folder_compare(*_folders(tmp_path))
    v = win.tabs.currentWidget()
    assert _wait(lambda: begun)
    v._on_refresh()
    assert _wait(lambda: stopped and len(begun) == 2), "앞 스캔은 그만두고 새 스캔이 이어받는다"
    assert begun == stopped * 2
    t = time.monotonic()
    win._close_tab(win.tabs.indexOf(v))
    assert time.monotonic() - t < 2 and len(stopped) == 2 and not go.is_set()


def test_progress_of_an_old_scan_is_dropped(win, tmp_path, monkeypatch):  # noqa: F811
    v = _open_folders(win, *_folders(tmp_path))
    before = v.status.currentMessage()
    v._rescan()
    old = v._scan_worker
    v._rescan()
    for signal in (old.progress, old.refine_progress, old.note_progress):
        signal.emit(1, 98765)
    old.noted.emit(0, (vn.FORMULA,))
    assert "98,765" not in v.status.currentMessage() and not v._entries[0].notes
    assert _wait(_scanned(v)) and v.status.currentMessage() == before


def test_unreadable_files_of_another_size_are_reported_and_not_remembered(tmp_path):
    a, b = _folders(tmp_path)
    whole = open(os.path.join(b, "b_formula.xlsx"), "rb").read()
    with open(os.path.join(b, "b_formula.xlsx"), "wb") as f:
        f.write(whole[:len(whole) // 2])
    deep, quick = fc.compare_folders(a, b), fc.compare_folders(a, b, deep=False)
    fc.refine_modified(quick)
    for entries in (deep, quick):
        entry = next(e for e in entries if e.rel_path == "b_formula.xlsx")
        assert entry.status == fc.MODIFIED and entry.error.startswith("B 파일을 읽지 못해 변경으로 표시합니다. ")
        assert not any(e.error for e in entries if e is not entry)
    assert len(fc._pair_equal_cache) == 3, "읽지 못한 답은 기억하지 않는다"


def test_filter_tooltip_names_what_it_shows(win, tmp_path):  # noqa: F811
    v = _open_folders(win, *_folders(tmp_path))
    assert v.diff_only_btn.toolTip() == "동일한 파일을 숨기고 변경 · 값 외 차이 · 한쪽에만 있는 파일만 표시합니다"
