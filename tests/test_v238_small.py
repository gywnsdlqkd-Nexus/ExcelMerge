# -*- coding: utf-8 -*-
"""v238 — 폴더 병합 준비를 경로로 기억 · JSON 줄바꿈을 원래 글자로 · DT 글자 값의 내용 표지.

  폴더   병합 준비를 목록 순번으로 기억해, 다시 스캔하는 사이 준비하면 순번이 밀려 **다른 파일**을 덮어썼다.
         저장 알림이 겹치면 준비가 사라졌고, 복사 중에 건 준비도 말없이 사라졌다.
  JSON   진짜 줄바꿈을 두 글자 '\\n' 으로 바꿔 읽어 둘의 차이를 놓치고, 엑셀로 병합하면 두 글자가 저장됐다.
  DT     글자 값이 text(37B) 로만 보여 길이가 같은 문구 변경이 '동일' 이었다.
모두 합성 데이터다.
"""
import json
import os
import shutil
import struct
import time

import openpyxl
import pytest
from PyQt5.QtWidgets import QApplication, QMenu, QMessageBox

from excelmerge.constants import DIR_A2B, DIR_B2A
from excelmerge.diff_engine import compute_diff
from excelmerge.folder_compare import content_equal
from excelmerge.loaders import clear_values_cache, load_json_as_matrix, load_values_any
from excelmerge.uasset_parser import load_uasset_as_matrix
from test_uasset_soft_path import _DT, _col, _fstr


def _pump(sec=0.05):
    end = time.time() + sec
    while time.time() < end:
        QApplication.instance().processEvents()
        time.sleep(0.005)


def _wait(pred, timeout=20.0):
    end = time.time() + timeout
    while time.time() < end:
        QApplication.instance().processEvents()
        if pred():
            return True
        time.sleep(0.01)
    return bool(pred())


# ── 폴더 ─────────────────────────────────────────────────────────────────────

class _Folder:
    """A · B 폴더와 그 비교 화면. 파일은 csv 한 줄 — 내용은 'A' 또는 'B'."""

    def __init__(self, tmp_path, monkeypatch, names=("b.csv", "c.csv", "d.csv"), only_a=()):
        from excelmerge import folder_view as fv
        from excelmerge.statusbar import StatusBar
        self.mod, self.mp = fv, monkeypatch
        self.a, self.b = tmp_path / "A", tmp_path / "B"
        for d in (self.a, self.b):
            d.mkdir()
        for n in (*names, *only_a):
            self.write("a", n)
        for n in names:
            self.write("b", n)
        self.questions, self.warnings = [], []
        self.on_question = lambda: None

        def ask(*a, **_k):
            self.questions.append(a[2])
            self.on_question()
            return QMessageBox.Yes
        monkeypatch.setattr(fv.QMessageBox, "question", staticmethod(ask))
        monkeypatch.setattr(fv.QMessageBox, "warning",
                            staticmethod(lambda *a, **k: self.warnings.append(a[2])))
        self.view = fv.FolderCompareView(StatusBar())
        self.view.show()
        self.view.set_folders(str(self.a), str(self.b))
        assert self.settle()

    def write(self, side, name, text=None):
        (self.a if side == "a" else self.b).joinpath(name).write_text(
            f"ID,V\n1,{text or side.upper()}\n", encoding="utf-8")

    def text(self, side, name):
        p = (self.a if side == "a" else self.b) / name
        return p.read_text(encoding="utf-8").split(",")[-1].strip() if p.exists() else None

    def idle(self):
        for w in (self.view._scan_worker, self.view._merge_worker):
            try:
                if w is not None and w.isRunning():
                    return False
            except RuntimeError:
                pass
        return True

    def settle(self):
        # 복사 스레드가 끝나고 화면이 그 신호를 받아 다시 스캔하기까지 '아무것도 돌지 않는' 틈이 있다 —
        # 한 번 쉰 뒤에도 멈춰 있어야 끝난 것이다(PC 가 바쁠 때만 드러났다).
        def still():
            if not (self.idle() and self.view._entries and not self.view._merging):
                return False
            _pump(0.05)
            return self.idle() and not self.view._merging
        return _wait(still)

    def slow(self, cls, sec=0.4):
        run = cls.run

        def delayed(worker):
            time.sleep(sec)
            run(worker)
        self.mp.setattr(cls, "run", delayed)

    def slow_scan(self):
        self.slow(self.mod.FolderScanWorker)

    def idx(self, name):
        return next(i for i, e in enumerate(self.view._entries) if e.rel_path == name)

    def stage(self, *names, d=DIR_A2B):
        self.view._stage_files([self.idx(n) for n in names], d)

    def staged(self):
        """{파일 이름: 방향} — 화면에 주황으로 보이는 것과 같은지도 함께 본다."""
        want = self.mod.DIFF_COLORS["staged"].name()
        shown = {self.view._entries[ia.data(0, self.mod._ROLE_ENTRY)].rel_path
                 for ia, _ib in self.view._pairs
                 if ia.data(0, self.mod._ROLE_ENTRY) >= 0
                 and ia.background(0).color().name() == want}
        got = {st.rel_path: st.direction for st in self.view._staged_files.values()}
        assert shown == set(got), f"화면 {shown} ↔ 준비 {set(got)}"
        return got

    def msg(self):
        return self.view.status.currentMessage()


@pytest.fixture
def folder(qapp, tmp_path, monkeypatch):
    made = []

    def make(**kw):
        made.append(_Folder(tmp_path, monkeypatch, **kw))
        return made[-1]
    yield make
    for f in made:
        f.view.shutdown()
        f.view.deleteLater()
    qapp.processEvents()


def test_staging_during_a_rescan_copies_the_chosen_file(folder):
    """새로고침 중(앞쪽에 새 파일이 생김)에 c 를 준비 → 예전엔 순번이 밀려 b 가 덮이고 c 는 그대로였다."""
    f = folder()
    f.write("a", "a_new.csv")
    f.slow_scan()
    f.view.refresh_btn.click()
    f.stage("c.csv")
    assert f.settle()
    assert f.view._entries[0].rel_path == "a_new.csv", "전제: 목록 앞에 파일이 끼었다"
    f.view._merge_execute("b")
    assert f.settle()
    assert [f.text("b", n) for n in ("b.csv", "c.csv", "d.csv")] == ["B", "A", "B"]


def test_overlapping_save_notices_keep_the_staged_files(folder):
    f = folder()
    f.stage("b.csv")
    f.stage("d.csv", d=DIR_B2A)
    f.slow_scan()
    f.view.note_file_changed(str(f.a / "b.csv"))
    _pump(0.1)
    f.view.note_file_changed(str(f.b / "b.csv"))
    assert f.settle()
    assert f.staged() == {"b.csv": DIR_A2B, "d.csv": DIR_B2A}
    assert f.view.merge_btn_a.isEnabled() and f.view.merge_btn_b.isEnabled()


def test_nothing_changes_while_the_merge_runs(folder):
    """복사가 도는 동안의 준비·취소·새로고침·재실행·폴더 변경은 받지 않고 이유를 알린다."""
    f = folder()
    f.stage("b.csv")
    f.stage("d.csv", d=DIR_B2A)
    f.slow(f.mod.FolderMergeWorker)
    f.view._merge_execute("b")
    token = f.view._scan_token
    for act in (lambda: f.stage("c.csv"),
                lambda: f.view._unstage_files([f.idx("d.csv")]),
                f.view.refresh_btn.click,
                lambda: f.view._merge_execute("a"),
                lambda: f.view._on_folder_chosen("a", str(f.b))):
        f.view.status.showMessage("")
        act()
        assert "파일을 복사하는 중입니다" in f.msg()
        assert not f.view.merge_btn_a.isEnabled() and not f.view.merge_btn_b.isEnabled()
    assert f.view._scan_token == token and len(f.questions) == 1
    assert f.view.folder_a() == str(f.a) == f.view.path_a.text()
    assert f.settle()
    assert f.staged() == {"d.csv": DIR_B2A}, "복사하지 않은 반대 방향 준비만 남는다"
    f.stage("c.csv")                                  # 끝나면 다시 받는다
    assert f.staged() == {"c.csv": DIR_A2B, "d.csv": DIR_B2A}
    assert [f.text("b", n) for n in ("b.csv", "c.csv", "d.csv")] == ["A", "B", "B"]


def test_scan_result_arriving_during_the_merge_does_not_drop_it(folder):
    """스캔이 끝나기 전에 병합을 실행 — 새로 복사된 파일을 '생긴 파일'로 보고 준비를 풀었다고 알리지 않는다."""
    f = folder(only_a=("n.csv",))
    f.stage("n.csv")
    f.slow_scan()
    f.view.rescan_keep_staged()
    f.slow(f.mod.FolderMergeWorker, 0.6)
    f.view._merge_execute("b")
    assert f.settle()
    assert f.text("b", "n.csv") == "A" and not f.view._staged_files
    assert "풀었습니다" not in f.msg()


@pytest.mark.parametrize("change", ["source gone", "target gone", "target appeared", "both gone"])
def test_staged_file_whose_pair_changed_is_dropped_with_a_note(folder, change):
    f = folder(only_a=("n.csv",))
    name = "n.csv" if change == "target appeared" else "c.csv"
    f.stage(name, "b.csv")
    f.slow_scan()
    f.view.rescan_keep_staged()
    if change in ("source gone", "both gone"):
        os.remove(f.a / name)
    if change in ("target gone", "both gone"):
        os.remove(f.b / name)
    if change == "target appeared":
        f.write("b", name, "딴것")
    assert f.settle()
    assert f.staged() == {"b.csv": DIR_A2B}
    assert "1개의 병합 준비 해제됨" in f.msg() and name in f.msg(), f.msg()
    f.view._merge_execute("b")
    assert f.settle()
    assert f.text("b", name) == {"source gone": "B", "target appeared": "딴것"}.get(change)
    assert f.text("b", "b.csv") == "A"


def test_staged_file_that_became_same_stays_staged(folder):
    f = folder()
    f.stage("c.csv")
    f.write("b", "c.csv", "A")
    f.view.rescan_keep_staged()
    assert f.settle()
    assert f.view._entries[f.idx("c.csv")].status == "same"
    assert f.staged() == {"c.csv": DIR_A2B}


@pytest.mark.parametrize("during_question", [False, True])
def test_merge_checks_the_pair_on_disk_before_copying(folder, during_question):
    """스캔한 뒤 받는 쪽에 같은 이름의 파일이 생겼다(확인 창이 떠 있는 동안도) — 덮지 않고 다시 읽는다."""
    f = folder(only_a=("n.csv",))
    f.stage("n.csv", "c.csv")

    def appear():
        f.write("b", "n.csv", "딴것")
    if during_question:
        f.on_question = appear
    else:
        appear()
    f.view._merge_execute("b")
    assert f.settle()
    assert len(f.questions) == int(during_question)
    assert f.warnings and "n.csv" in f.warnings[0] and "c.csv" not in f.warnings[0]
    assert (f.text("b", "n.csv"), f.text("b", "c.csv")) == ("딴것", "B"), "하나라도 어긋나면 아무것도 쓰지 않는다"
    assert f.staged() == {"c.csv": DIR_A2B}
    f.on_question = lambda: None
    f.view._merge_execute("b")
    assert f.settle()
    assert f.text("b", "c.csv") == "A"


def test_copy_failure_is_reported_even_when_scans_overlap(folder):
    import stat
    f = folder()
    f.stage("b.csv")
    os.chmod(f.b / "b.csv", stat.S_IREAD)
    f.slow_scan()
    token = f.view._scan_token
    f.view._merge_execute("b")
    assert _wait(lambda: f.view._scan_token > token)
    f.view.note_file_changed(str(f.a / "c.csv"))      # 병합 뒤 스캔이 끝나기 전에 저장 알림
    assert f.settle()
    os.chmod(f.b / "b.csv", stat.S_IWRITE | stat.S_IREAD)
    assert len(f.warnings) == 1 and "b.csv" in f.warnings[0]
    assert f.text("b", "b.csv") == "B"


def test_folder_change_blocks_staging_until_the_new_list(folder, tmp_path):
    """폴더를 바꾼 뒤 스캔이 끝나기 전의 화면은 앞 폴더 목록이다 — 그 파일이 새 폴더로 복사되지 않게."""
    f = folder()
    f.stage("b.csv")
    other = tmp_path / "C"
    shutil.copytree(f.b, other)
    f.slow_scan()
    f.view._on_folder_chosen("b", str(other))
    assert f.staged() == {}
    f.stage("c.csv")
    assert f.staged() == {} and "목록을 불러오는 중" in f.msg()
    assert f.settle()
    f.stage("c.csv")
    assert f.staged() == {"c.csv": DIR_A2B}


def test_menu_choice_survives_a_scan_that_ends_while_it_is_open(folder, monkeypatch):
    f = folder()
    f.write("a", "a_new.csv")
    tree = f.view.tree_a
    item = f.view._pairs[f.idx("c.csv")][0]
    pos = tree.visualItemRect(item).center()

    def choose(menu, _pos):
        f.view.rescan_keep_staged()
        assert f.settle()
        return next(a for a in menu.actions() if a.text().startswith("A → B"))
    monkeypatch.setattr(QMenu, "exec_", choose)
    f.view._show_merge_menu(tree, pos)
    assert f.staged() == {"c.csv": DIR_A2B}


def test_names_differing_only_in_case_are_one_pair(folder):
    f = folder(names=("b.csv",))
    f.write("a", "Data_X.csv")
    f.write("b", "data_x.csv")
    f.view.rescan_keep_staged()
    assert f.settle()
    f.stage("Data_X.csv")
    f.view.rescan_keep_staged()
    assert f.settle()
    assert f.staged() == {"Data_X.csv": DIR_A2B}
    f.view._merge_execute("b")
    assert f.settle()
    assert f.text("b", "data_x.csv") == "A" and len(os.listdir(f.b)) == 2


# ── JSON 줄바꿈 ──────────────────────────────────────────────────────────────

def _json(path, *texts):
    path.write_text(json.dumps([{"ID": i, "T": t} for i, t in enumerate(texts, 1)],
                               ensure_ascii=False), encoding="utf-8")
    return str(path)


def _xlsx(path, *texts):
    wb = openpyxl.Workbook()
    wb.active.append(["ID", "T"])
    for i, t in enumerate(texts, 1):
        wb.active.append([i, t])
    wb.save(str(path))
    return str(path)


NL = ("a\nb", "탭\t뒤", "줄\r\n끝", "글자 \\n 그대로", "끝 줄바꿈\n")


def test_json_newline_and_the_two_letters_are_different(tmp_path):
    a = _json(tmp_path / "a.json", "a\nb", "x\ty", "같음\n둘")
    b = _json(tmp_path / "b.json", "a\\nb", "x\\ty", "같음\n둘")
    dm, _meta = compute_diff(load_json_as_matrix(a), load_json_as_matrix(b), key_col=0, key_row=0)
    assert [row[1][0] for row in dm[1:]] == ["modified", "modified", "same"]
    assert not content_equal(a, b), "폴더 비교가 '동일' 로 숨긴다"
    assert content_equal(a, _json(tmp_path / "c.json", "a\nb", "x\ty", "같음\n둘"))


def test_json_and_xlsx_with_the_same_text_are_same(tmp_path):
    """엑셀은 셀 안 CRLF 를 _x000D_ 로 적는다 — 읽으면 \\r\\n 이고 json 의 \\r\\n 과 같다."""
    j = load_json_as_matrix(_json(tmp_path / "a.json", *NL))
    x = load_values_any(_xlsx(tmp_path / "a.xlsx", *NL))
    assert j == x == [["ID", "T"]] + [[str(i), t] for i, t in enumerate(NL, 1)]


@pytest.fixture
def win(qapp, monkeypatch):
    from excelmerge import diff_view as dv
    from excelmerge.main_window import MainWindow
    for kind in ("information", "warning", "critical"):
        monkeypatch.setattr(dv.QMessageBox, kind, staticmethod(lambda *a, **k: None))
    monkeypatch.setattr(dv.QMessageBox, "question", staticmethod(lambda *a, **k: QMessageBox.Yes))
    w = MainWindow()
    w.show()
    yield w
    for v in [w.tabs.widget(i) for i in range(w.tabs.count())]:
        if hasattr(v, "_staged"):
            v._staged.clear()
    w.close()
    w.deleteLater()
    qapp.processEvents()


def _compared(view):
    return bool(view._diff_matrix) and view.status.currentMessage().startswith("비교 완료")


def test_merging_json_into_xlsx_writes_real_newlines(win, tmp_path):
    a = _json(tmp_path / "a.json", *NL)
    b = _xlsx(tmp_path / "b.xlsx", *(f"old{i}" for i in range(len(NL))))
    view = win.open_file_compare(a, b)
    assert _wait(lambda: _compared(view))
    for r in range(1, len(NL) + 1):
        view._staged[(r, 1)] = DIR_A2B
    view._save_staged("b")
    assert _wait(lambda: not view._saving_now() and _compared(view))
    clear_values_cache()
    assert [r[1] for r in load_values_any(b)[1:]] == list(NL)
    assert _wait(lambda: view._count_changed() == 0), "저장한 뒤 다시 비교하면 같아야 한다"


def test_values_keep_the_real_characters(win, tmp_path):
    """그리기만 기호를 쓴다 — 셀값란·복사에는 원래 글자가 간다."""
    a = _json(tmp_path / "a.json", "첫 줄\n둘째 10%")
    b = _json(tmp_path / "b.json", "첫 줄\n둘째 90%")
    view = win.open_file_compare(a, b)
    assert _wait(lambda: _compared(view))
    tbl = view.panel_a.table
    tbl._select_range(1, 1, 1, 1)
    QApplication.instance().processEvents()
    assert view.panel_a.cell_edit.text() == "첫 줄\n둘째 10%"
    view.panel_a._copy_selection_as_tsv()
    assert QApplication.clipboard().text() == '"첫 줄\n둘째 10%"'
    assert tbl.model().display_text(1, 1) == "첫 줄\n둘째 10%"


# ── 한 줄로 그리기 ───────────────────────────────────────────────────────────

def _table(status, own, other):
    from excelmerge.widgets import ExcelTableView
    t = ExcelTableView("a")
    t.populate([[(status, own, other)]], "a", set(), {}, [(0, 0)], set())
    t.resize(420, 160)
    t.setColumnWidth(0, 360)
    t.show()
    QApplication.instance().processEvents()
    return t


def _cell_image(t):
    QApplication.instance().processEvents()
    return t.viewport().grab(t.visualRect(t.model().index(0, 0))).toImage()


def test_symbols_keep_the_character_positions():
    from excelmerge.widgets import one_line_text
    s = "a\nb\r\nc\td\u2028e 한글"
    assert len(one_line_text(s)) == len(s) and one_line_text(s).isprintable()
    plain = "보통 글자 \\n 두 글자"
    assert one_line_text(plain) is plain


@pytest.mark.parametrize("own, other, start, end", [
    ("one\ntwo", "one\ntXo", 5, 6), ("줄\r\n가나", "줄\r\n가다", 4, 5), ("a\tb", "a b", 1, 2)])
def test_change_after_a_newline_is_visible_at_the_default_height(qapp, own, other, start, end):
    """기본 행 높이에서도 둘째 줄의 변경이 보이고, 강조가 바뀐 글자 위에 찍힌다(엑셀·JSON 같은 규칙)."""
    from PyQt5.QtGui import QFontMetrics
    from excelmerge.widgets import CELL_DIFF_HL, one_line_text
    t = _table("modified", own, other)
    img = _cell_image(t)
    hl = CELL_DIFF_HL.rgb() & 0xFFFFFF
    xs = {x for x in range(img.width()) for y in range(img.height())
          if img.pixel(x, y) & 0xFFFFFF == hl}
    fm, line = QFontMetrics(t.font()), one_line_text(own)
    lo, hi = fm.horizontalAdvance(line, start), fm.horizontalAdvance(line, end)
    assert xs and lo - 2 <= min(xs) and max(xs) <= hi + 6, (sorted(xs)[:1], sorted(xs)[-1:], lo, hi)
    t.deleteLater()


def test_unchanged_multiline_cell_shows_every_line(qapp):
    """강조가 없는 칸(같음·준비)도 둘째 줄이 보인다 — 예전엔 '첫 줄…' 만 보였다. 행을 늘리면 여러 줄 그대로.
    시험 환경에는 글꼴이 없어 픽셀 대신 스타일이 받은 글자를 본다."""
    from PyQt5.QtWidgets import QProxyStyle, QStyle
    drawn = []

    class _Spy(QProxyStyle):
        def drawControl(self, el, opt, painter, widget=None):
            if el == QStyle.CE_ItemViewItem and opt.text:
                drawn.append(opt.text)
            super().drawControl(el, opt, painter, widget)
    t = _table("same", "첫 줄\n둘째", "첫 줄\n둘째")
    spy = _Spy()
    t.setStyle(spy)
    _cell_image(t)
    assert set(drawn) == {"첫 줄↵둘째"}
    t.setRowHeight(0, 60)
    drawn.clear()
    _cell_image(t)
    assert set(drawn) == {"첫 줄\u2028둘째"}
    t.setStyle(None)
    t.deleteLater()


def test_cell_box_highlight_is_not_shifted_by_crlf(qapp):
    from PyQt5.QtGui import QColor, QTextCursor
    from excelmerge.widgets import CellEditWidget
    w = CellEditWidget()
    w.set_highlighted("a\r\nb\r\ncXd", [(7, 8)], QColor("#ff0000"))
    cur, hit = QTextCursor(w.document()), []
    while cur.movePosition(QTextCursor.NextCharacter):
        if cur.charFormat().background().color() == QColor("#ff0000"):
            hit.append(w.toPlainText()[cur.position() - 1])
    assert hit == ["X"]
    w.deleteLater()


# ── DT uasset ────────────────────────────────────────────────────────────────

def _base_text(text, key="KEY_1", flags=0):
    return struct.pack("<Ib", flags, 0) + _fstr("ns") + _fstr(key) + _fstr(text)


def _dt(tmp_path, name, build, extra=()):
    d = _DT(extra_names=("TextProperty", "StructProperty", *extra))
    d.row("R1", d.int_("Id", 1), build(d), d.int_("End", 7))
    return d.save(tmp_path, name)


def _text(raw):
    return lambda d: d._tag("V", "TextProperty", raw(d) if callable(raw) else raw)


def _struct(kind, raw):
    return lambda d: d._tag("V", "StructProperty", raw(d) if callable(raw) else raw,
                            extra=d.fname(kind) + b"\0" * 16)


def _table_text(table, key):
    return lambda d: struct.pack("<Ib", 0, 11) + d.fname(table) + _fstr(key)


SAME_LENGTH = [
    ("문구", _text(_base_text("Attack 10%")), _text(_base_text("Attack 90%"))),
    ("키", _text(_base_text("Attack", "KEY_1")), _text(_base_text("Attack", "KEY_2"))),
    ("문자열표 키", _text(_table_text("/Game/ST_UI", "Name_A")), _text(_table_text("/Game/ST_UI", "Name_B"))),
    ("문자열표", _text(_table_text("/Game/ST_UI", "Name_A")), _text(_table_text("/Game/ST_PC", "Name_A"))),
    ("좌표", _struct("Vector", struct.pack("<3d", 0, 0, 1)), _struct("Vector", struct.pack("<3d", 0, 0, 2))),
    ("경로", _struct("SoftObjectPath", lambda d: d._soft_value("/Game/A", "A")),
     _struct("SoftObjectPath", lambda d: d._soft_value("/Game/B", "B"))),
]


@pytest.mark.parametrize("what, old, new", SAME_LENGTH, ids=[c[0] for c in SAME_LENGTH])
def test_a_change_of_the_same_length_is_a_change(tmp_path, what, old, new):
    a, b = _dt(tmp_path, "a.uasset", old), _dt(tmp_path, "b.uasset", new)
    assert _col(a, "V") != _col(b, "V")
    assert _col(a, "End") == {"R1": "7"}
    assert not content_equal(a, b), "폴더 비교가 '변경' 을 '동일' 로 바꿔 숨긴다"


@pytest.mark.parametrize("what, old, new", SAME_LENGTH, ids=[c[0] for c in SAME_LENGTH])
def test_other_names_in_the_package_do_not_fake_a_change(tmp_path, what, old, new):
    """이름이 늘어 이름표 번호가 밀려도(차수가 바뀔 때마다) 같은 내용은 같은 글자다."""
    a = _dt(tmp_path, "a.uasset", old)
    b = _dt(tmp_path, "b.uasset", old, extra=("Zzz_1", "Zzz_2"))
    assert open(a, "rb").read() != open(b, "rb").read()
    assert load_uasset_as_matrix(a) == load_uasset_as_matrix(b)
    assert content_equal(a, b)


def test_text_shows_size_and_a_short_mark(tmp_path):
    import re
    v = _col(_dt(tmp_path, "a.uasset", _text(_base_text("Attack 10%"))), "V")["R1"]
    assert re.fullmatch(r"text\(\d+B #[0-9a-f]{6}\)", v), v


def test_unknown_text_kind_gets_no_mark(tmp_path):
    """안에 이름 번호가 있을 수 있는 종류 — 거짓 변경을 내느니 예전 표기로 둔다."""
    raw = struct.pack("<Ib", 0, 12) + b"\1\2\3\4"
    assert _col(_dt(tmp_path, "a.uasset", _text(raw)), "V") == {"R1": "text(9B)"}


def test_zero_struct_does_not_depend_on_the_first_name(tmp_path):
    """0 이 이어진 8바이트 struct 는 이름 0번으로도 읽힌다 — 이름표에 기대지 않고 크기로 가른다."""
    zero = _struct("DeprecateSlateVector2D", b"\0" * 8)
    a = _dt(tmp_path, "a.uasset", zero)
    d = _DT(extra_names=("TextProperty", "StructProperty"))
    d.names[:2] = ["IntProperty", "None"]
    d.row("R1", d.int_("Id", 1), zero(d), d.int_("End", 7))
    assert _col(a, "V") == _col(d.save(tmp_path, "b.uasset"), "V")
