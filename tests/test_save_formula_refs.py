# -*- coding: utf-8 -*-
"""병합 저장과 수식 — 다시 계산 · 다른 시트 참조 · 이름 정의 · #REF! 확인(2026-12-21 검수).

  · 값을 바꾸면 수식 결과 캐시(<v>)가 낡는다. calcChain 만 빼서는 Excel 이 다시 계산하지 않아
    옛 결과가 보였다 → 수식이 있는 통합문서는 calcPr fullCalcOnLoad="1".
  · 행을 지우면 다른 시트의 'Data'!A5 · Data!A5 와 이름 정의도 Excel 처럼 당긴다.
  · 행 삭제로 수식이 **새로** #REF! 가 되면 쓰기 전에 묻는다(아니요 = 파일 그대로).
합성 데이터만 쓴다.
"""
import time
import zipfile

import openpyxl
import pytest
from lxml import etree
from openpyxl.workbook.defined_name import DefinedName
from PyQt5.QtWidgets import QApplication

from excelmerge import xlsx_writer as xw
from excelmerge.loaders import clear_values_cache, load_values_any

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def _book(path, data_rows, ref_rows=None, names=None, data_title="Data"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = data_title
    for r in data_rows:
        ws.append(r)
    if ref_rows is not None:
        ws2 = wb.create_sheet("Ref")
        for r in ref_rows:
            ws2.append(r)
    for n, v in (names or {}).items():
        wb.defined_names[n] = DefinedName(n, attr_text=v)
    wb.save(str(path))
    return str(path)


def _formulas(path, sheet):
    wb = openpyxl.load_workbook(path)
    return [[c.value for c in row] for row in wb[sheet].iter_rows()]


def _calcpr(path):
    with zipfile.ZipFile(path) as z:
        root = etree.fromstring(z.read("xl/workbook.xml"))
    return root.find(f"{{{NS}}}calcPr"), [etree.QName(c).localname for c in root]


DATA = [["ID", "V"], [1, "a"], [2, "b"], [3, "c"], [4, "d"], [5, "e"]]


# ── 다시 계산 ──────────────────────────────────────────────────────────────────

def test_a_book_with_formulas_recalculates_on_load(tmp_path):
    p = _book(tmp_path / "f.xlsx", DATA + [[6, "=A6+1"]])
    info = {}
    xw._write_patches_to_file(p, {"B2": "x"}, info=info)
    calc, _ = _calcpr(p)
    assert calc is not None and calc.get("fullCalcOnLoad") == "1"
    assert info["recalc"] is True


def test_a_book_without_formulas_is_left_alone(tmp_path):
    p = _book(tmp_path / "n.xlsx", DATA)
    with zipfile.ZipFile(p) as z:
        before = z.read("xl/workbook.xml")
    info = {}
    xw._write_patches_to_file(p, {"B2": "x"}, info=info)
    with zipfile.ZipFile(p) as z:
        assert z.read("xl/workbook.xml") == before
    assert info["recalc"] is False


def test_a_formula_on_another_sheet_counts(tmp_path):
    p = _book(tmp_path / "o.xlsx", DATA, ref_rows=[["=Data!B2"]])
    xw._write_patches_to_file(p, {"B3": "x"}, sheet_name="Data")
    assert _calcpr(p)[0].get("fullCalcOnLoad") == "1"


def test_a_new_calcpr_goes_before_extlst():
    wb = (f'<workbook xmlns="{NS}"><sheets/><definedNames/><extLst/></workbook>').encode()
    out = xw._rewrite_workbook_xml(wb, set(), None, [], True)
    root = etree.fromstring(out)
    assert [etree.QName(c).localname for c in root] == ["sheets", "definedNames", "calcPr", "extLst"]
    assert xw._rewrite_workbook_xml(out, set(), None, [], True) is None   # 이미 있으면 그대로


# ── 다른 시트 · 이름 정의 ─────────────────────────────────────────────────────

def test_other_sheets_follow_a_row_deletion(tmp_path):
    p = _book(tmp_path / "x.xlsx", DATA, data_title="My Data", ref_rows=[
        ["='My Data'!B5", "=SUM('My Data'!A2:A6)", "=A1", "=B2"],
    ])
    xw._write_patches_to_file(p, {}, delete_row_nums={3}, sheet_name="My Data")
    assert _formulas(p, "Ref") == [["='My Data'!B4", "=SUM('My Data'!A2:A5)", "=A1", "=B2"]]


def test_unquoted_sheet_prefix_and_defined_names(tmp_path):
    p = _book(tmp_path / "d.xlsx", DATA, ref_rows=[["=Data!B6"]],
              names={"Rng": "Data!$A$2:$B$6", "Other": "Ref!$A$1:$A$5"})
    xw._write_patches_to_file(p, {}, delete_row_nums={2, 3}, sheet_name="Data")
    assert _formulas(p, "Ref") == [["=Data!B4"]]
    wb = openpyxl.load_workbook(p)
    assert wb.defined_names["Rng"].attr_text == "Data!$A$2:$B$4"
    assert wb.defined_names["Other"].attr_text == "Ref!$A$1:$A$5"   # 다른 시트 이름은 그대로


# ── #REF! 확인 ────────────────────────────────────────────────────────────────

def _chain(tmp_path):
    rows = [["ID", "V"], [100, "a"]] + [[f"=A{r}+1", v] for r, v in zip(range(2, 6), "bcde")]
    return _book(tmp_path / "c.xlsx", rows)


def test_a_new_ref_error_stops_the_write(tmp_path):
    p = _chain(tmp_path)
    with open(p, "rb") as f:
        before = f.read()
    with pytest.raises(xw.RefBreaksError) as ei:
        xw._write_patches_to_file(p, {}, delete_row_nums={3}, allow_ref_breaks=False)
    assert ei.value.breaks == [{"sheet": "Data", "cell": "A4", "formula": "=A3+1"}]
    with open(p, "rb") as f:
        assert f.read() == before, "묻기 전에는 파일을 바꾸지 않는다"


def test_allowed_ref_breaks_are_written_like_excel(tmp_path):
    p = _chain(tmp_path)
    info = {}
    xw._write_patches_to_file(p, {}, delete_row_nums={3}, info=info)
    col_a = [r[0] for r in _formulas(p, "Data")]
    assert col_a == ["ID", 100, "=#REF!+1", "=A3+1", "=A4+1"]
    assert len(info["ref_breaks"]) == 1


def test_breaks_on_another_sheet_and_in_names_are_reported(tmp_path):
    p = _book(tmp_path / "r.xlsx", DATA, ref_rows=[["=Data!B3", "=Data!B4"]],
              names={"One": "Data!$B$3"})
    with pytest.raises(xw.RefBreaksError) as ei:
        xw._write_patches_to_file(p, {}, delete_row_nums={3}, sheet_name="Data",
                                  allow_ref_breaks=False)
    got = sorted((b["sheet"] or "", b["cell"]) for b in ei.value.breaks)
    assert got == [("", "이름 One"), ("Ref", "A1")]


def test_existing_ref_errors_are_not_counted(tmp_path):
    p = _book(tmp_path / "e.xlsx", DATA + [["=#REF!+1", "=A2"]])
    xw._write_patches_to_file(p, {}, delete_row_nums={4}, allow_ref_breaks=False)   # 묻지 않는다


def test_a_shared_formula_follower_reports_its_old_address():
    """공유 수식 추종자 — 원래 자리(삭제 전 좌표)와 그 자리의 수식으로 알린다."""
    sheet = (f'<worksheet xmlns="{NS}"><sheetData>'
             '<row r="1"><c r="A1"><v>1</v></c></row>'
             '<row r="2"><c r="A2"><f t="shared" ref="A2:A4" si="0">A1+1</f><v>2</v></c></row>'
             '<row r="3"><c r="A3"><f t="shared" si="0"/><v>3</v></c></row>'
             '<row r="4"><c r="A4"><f t="shared" si="0"/><v>4</v></c></row>'
             '</sheetData></worksheet>').encode()
    out = {}
    xw._patch_sheet_xml(sheet, {}, [], {2}, set(), None, "S", out=out)
    assert out["breaks"] == [{"sheet": "S", "cell": "A3", "formula": "=A2+1"}]


# ── 3파일 ────────────────────────────────────────────────────────────────────

def test_three_way_collects_breaks_before_replacing(tmp_path):
    from excelmerge.diff3_workers import write_merge3
    import native_s1_support as S
    rows = [["ID", "V"], [100, "a"], ["=A2+1", "b"], ["=A3+1", "c"]]
    base = _book(tmp_path / "b.xlsx", rows)
    left = _book(tmp_path / "l.xlsx", [rows[0], rows[1], rows[3]])   # 왼쪽이 2번 키 행 삭제
    right = _book(tmp_path / "r.xlsx", rows)
    out = str(tmp_path / "out.xlsx")
    import shutil
    shutil.copyfile(base, out)
    with open(out, "rb") as f:
        before = f.read()
    sheets = S.three_way_inputs(left, base, right, ["Data"])
    with pytest.raises(xw.RefBreaksError):
        write_merge3(base, out, sheets, {"L": left, "R": right}, allow_ref_breaks=False)
    with open(out, "rb") as f:
        assert f.read() == before
    info = {}
    write_merge3(base, out, sheets, {"L": left, "R": right}, info=info)
    assert info["recalc"] and info["ref_breaks"]


# ── 화면: 2파일 저장이 묻고, 답대로 한다 ──────────────────────────────────────

def _wait(pred, timeout=20.0):
    app = QApplication.instance()
    end = time.time() + timeout
    while time.time() < end:
        app.processEvents()
        if pred():
            return True
        time.sleep(0.01)
    return bool(pred())


@pytest.fixture
def chain_view(qapp, tmp_path, monkeypatch):
    """B 의 4행(키 3)을 지우는 저장 — B5 의 =B4 가 #REF! 가 된다."""
    from excelmerge import diff_view as dv_mod
    from excelmerge.main_window import MainWindow
    shown = []
    monkeypatch.setattr(dv_mod.QMessageBox, "information",
                        staticmethod(lambda *a, **k: shown.append(a[2])))
    asked, answer = [], [dv_mod.QMessageBox.No]

    def question(*a, **k):
        asked.append(a[2])
        return answer[0]
    monkeypatch.setattr(dv_mod.QMessageBox, "question", staticmethod(question))
    a = _book(tmp_path / "a.xlsx", [["K", "V"], ["1", "x"], ["2", "y"], ["4", "z"]])
    b = _book(tmp_path / "b.xlsx", [["K", "V"], ["1", "x"], ["2", "y"], ["3", "w"], ["4", "=B4"]])
    win = MainWindow()
    win.show()
    view = win.open_file_compare(a, b)
    assert _wait(lambda: bool(view._diff_matrix) and view.status.currentMessage().startswith("비교 완료"))
    yield view, b, asked, answer, shown
    win.close(); win.deleteLater(); qapp.processEvents()


def _stage_row_3(view):
    """B 에만 있는 키 '3' 행의 칸 하나를 A→B 로 — 행째 삭제가 된다."""
    from excelmerge.constants import DIR_A2B
    r = next(i for i, (x, y) in enumerate(view._diff_row_meta) if x is None)
    view.panel_b.table._select_range(r, 1, r, 1)
    QApplication.instance().processEvents()
    view._stage_selected(DIR_A2B)
    assert set(view._staged) == {(r, 0), (r, 1)}, view._staged


def _saved(view):
    return _wait(lambda: not view._saving_now() and not getattr(view, "_save_in_flight", False)
                 and view.status.currentMessage().startswith(("비교 완료", "저장 완료", "저장 취소")))


def test_two_way_no_keeps_the_file(chain_view):
    view, b, asked, answer, shown = chain_view
    with open(b, "rb") as f:
        before = f.read()
    _stage_row_3(view)
    view._save_staged("b")
    assert _saved(view), view.status.currentMessage()
    assert len(asked) == 1 and "수식 1개와 이를 참조하는 수식에 #REF!" in asked[0] and "B5 =B4" in asked[0], asked
    with open(b, "rb") as f:
        assert f.read() == before
    assert view.status.currentMessage().startswith("저장 취소")
    assert view._staged, "취소했으니 병합 준비는 그대로"


def test_two_way_yes_saves_and_mentions_recalc(chain_view):
    view, b, asked, answer, shown = chain_view
    from excelmerge import diff_view as dv_mod
    answer[0] = dv_mod.QMessageBox.Yes
    _stage_row_3(view)
    view._save_staged("b")
    assert _wait(lambda: bool(shown)), view.status.currentMessage()
    assert len(asked) == 1
    assert "수식은 Excel에서 열 때 다시 계산됩니다" in shown[-1], shown
    clear_values_cache()
    assert [r[0] for r in load_values_any(b)] == ["K", "1", "2", "4"]
    assert _formulas(b, "Data")[3] == ["4", "=#REF!"]


# ── 화면: 3파일 저장도 같다 ────────────────────────────────────────────────────

@pytest.mark.parametrize("yes", [False, True])
def test_three_way_view_asks_before_writing(qapp, tmp_path, monkeypatch, yes):
    from excelmerge import diff3_view as dv
    from excelmerge.main_window import MainWindow
    shown, asked = [], []
    monkeypatch.setattr(dv.QMessageBox, "information",
                        staticmethod(lambda *a, **k: shown.append(a[2])))
    for name in ("warning", "critical"):
        monkeypatch.setattr(dv.QMessageBox, name, staticmethod(lambda *a, **k: None))

    def question(*a, **k):
        asked.append(a[2])
        return dv.QMessageBox.Yes if yes else dv.QMessageBox.No
    monkeypatch.setattr(dv.QMessageBox, "question", staticmethod(question))
    rows = [["K", "V"], ["1", "x"], ["2", "y"], ["3", "=B3"]]
    base = _book(tmp_path / "base.xlsx", rows)
    left = _book(tmp_path / "left.xlsx", [rows[0], rows[1], ["3", "=B3"]])   # 키 2 행 삭제
    right = _book(tmp_path / "right.xlsx", rows)
    with open(base, "rb") as f:
        before = f.read()
    win = MainWindow()
    win.show()
    try:
        view = win.open_merge3(left, base, right, "")
        assert _wait(lambda: bool(view._matrix)
                     and view.status.currentMessage().startswith("비교 완료"))
        view._auto_merge()
        view._save()
        assert _wait(lambda: not view._saving_now() and (shown or view.status.currentMessage()
                                                         .startswith("저장 취소")))
        assert len(asked) == 1 and "#REF!" in asked[0] and "B4 =B3" in asked[0], asked
        with open(base, "rb") as f:
            same = f.read() == before
        if yes:
            assert not same and "다시 계산됩니다" in shown[-1], shown
            assert _formulas(base, "Data")[-1] == ["3", "=#REF!"]
        else:
            assert same and not shown
    finally:
        win.close(); win.deleteLater(); qapp.processEvents()


# ── 화면: 2파일에서 여러 시트를 한 번에 저장할 때 ──────────────────────────────

def _two_sheets(path, s1, s2):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "S1"
    for r in s1:
        ws.append(r)
    ws2 = wb.create_sheet("S2")
    for r in s2:
        ws2.append(r)
    wb.save(str(path))
    return str(path)


@pytest.mark.parametrize("yes", [False, True])
def test_two_way_multi_sheet_asks_once_before_writing_any_sheet(qapp, tmp_path, monkeypatch, yes):
    """두 시트에 행 삭제 준비가 있고 둘 다 #REF! 를 만든다 — 쓰기 전에 한 번만 묻는다.
    (시트마다 쓰다가 뒤 시트에서 멈추면 앞 시트가 이미 쓰여, '예' 로 다시 저장할 때 앞 시트 행이
    두 번 지워지거나 '밖에서 바뀜' 가드에 막혔다 — 두 갈래를 합칠 때 생긴 경우.)"""
    from excelmerge import diff_view as dv_mod
    from excelmerge.constants import DIR_A2B
    from excelmerge.main_window import MainWindow
    shown, asked = [], []
    monkeypatch.setattr(dv_mod.QMessageBox, "information",
                        staticmethod(lambda *a, **k: shown.append(a[2])))
    monkeypatch.setattr(dv_mod.QMessageBox, "warning",
                        staticmethod(lambda *a, **k: shown.append("경고: " + a[2])))

    def question(*a, **k):
        asked.append(a[2])
        return dv_mod.QMessageBox.Yes if yes else dv_mod.QMessageBox.No
    monkeypatch.setattr(dv_mod.QMessageBox, "question", staticmethod(question))
    a = _two_sheets(tmp_path / "a.xlsx",
                    [["K", "V"], ["1", "x"], ["2", "y"], ["4", "z"]],
                    [["K", "V"], ["1", "x"], ["4", "z"]])
    b = _two_sheets(tmp_path / "b.xlsx",
                    [["K", "V"], ["1", "x"], ["2", "y"], ["3", "w"], ["4", "=B4"]],
                    [["K", "V"], ["1", "x"], ["3", "w"], ["4", "=B3"]])
    with open(b, "rb") as f:
        before = f.read()

    def compared():
        return bool(view._diff_matrix) and view.status.currentMessage().startswith("비교 완료")

    def stage_b_only_row():
        r = next(i for i, (x, y) in enumerate(view._diff_row_meta) if x is None)
        view.panel_b.table._select_range(r, 1, r, 1)
        qapp.processEvents()
        view._stage_selected(DIR_A2B)
        assert (r, 0) in view._staged and (r, 1) in view._staged, view._staged

    win = MainWindow()
    win.show()
    try:
        view = win.open_file_compare(a, b)
        assert _wait(compared)
        if view._current_sheet != "S1":
            view.sheet_tabs.setCurrentIndex(view._sheet_names.index("S1"))
            assert _wait(lambda: view._current_sheet == "S1" and compared())
        stage_b_only_row()
        view.sheet_tabs.setCurrentIndex(view._sheet_names.index("S2"))
        assert _wait(lambda: view._current_sheet == "S2" and compared())
        stage_b_only_row()
        view._save_staged("b")
        assert _wait(lambda: not view._saving_now() and not view._save_in_flight
                     and (shown or view.status.currentMessage().startswith("저장 취소"))), \
            view.status.currentMessage()
        assert len(asked) == 1, asked
        assert "수식 2개와 이를 참조하는 수식에 #REF!" in asked[0], asked
        if not yes:
            with open(b, "rb") as f:
                assert f.read() == before, "묻기 전에 어느 시트도 쓰지 않는다"
            assert view._staged, "취소했으니 병합 준비는 그대로"
            return
        assert not any(s.startswith("경고: ") for s in shown), shown
        assert "다시 계산됩니다" in shown[-1], shown
        clear_values_cache()
        assert [r[0] for r in load_values_any(b, None, "S1")] == ["K", "1", "2", "4"]
        clear_values_cache()
        assert [r[0] for r in load_values_any(b, None, "S2")] == ["K", "1", "4"], \
            "행이 한 번만 지워져야 한다"
        assert _formulas(b, "S1")[3] == ["4", "=#REF!"]
        assert _formulas(b, "S2")[2] == ["4", "=#REF!"]
    finally:
        win.close(); win.deleteLater(); qapp.processEvents()


# ── 검수 보완 F5 ──────────────────────────────────────────────────────────────

def test_a_manual_calc_book_says_f9_instead_of_recalc_on_open(tmp_path):
    """수동 계산 통합문서는 Excel 이 fullCalcOnLoad 를 따르지 않는다 — '열 때 다시 계산됩니다' 는 사실이
    아니다. 계산 방식은 그대로 두고 F9 를 안내한다."""
    from excelmerge import save_guard
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    for r in DATA + [[6, "=A6+1"]]:
        ws.append(r)
    wb.calculation.calcMode = "manual"
    p = str(tmp_path / "m.xlsx")
    wb.save(p)
    info = {}
    xw._write_patches_to_file(p, {"B2": "x"}, info=info)
    calc, _ = _calcpr(p)
    assert calc.get("calcMode") == "manual", "사용자가 고른 계산 방식을 바꿨다"
    assert info["recalc"] and info["manual_calc"]

    class W:
        recalc, manual_calc = True, True
    note = save_guard.recalc_note(W())
    assert "F9" in note and "열 때 다시 계산됩니다" not in note
    W.manual_calc = False
    assert save_guard.recalc_note(W()).strip() == save_guard.RECALC_NOTE
    auto = _book(tmp_path / "a.xlsx", DATA + [[6, "=A6+1"]])
    info = {}
    xw._write_patches_to_file(auto, {"B2": "x"}, info=info)
    assert info["recalc"] and not info["manual_calc"]


def test_another_sheet_pointing_one_row_off_is_not_a_false_circular_ref(tmp_path):
    """다른 시트 Calc!B4 = Data!B5 를 행 삭제로 Data!B4 로 당기면, 고친 시트 이름으로 모든 시트를 보던 순환
    검사가 '자기 셀' 로 오판해 저장을 통째로 막았다(수정 전 코드로는 저장됐다)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    for r in [["ID", "V"]] + [[i, i * 10] for i in range(1, 7)]:
        ws.append(r)
    calc = wb.create_sheet("Calc")
    for i in range(1, 7):
        calc.cell(row=i, column=2, value=f"=Data!B{i + 1}")
    p = str(tmp_path / "c.xlsx")
    wb.save(p)
    xw._write_patches_to_file(p, {}, delete_row_nums={4}, sheet_name="Data", allow_ref_breaks=True)
    got = [r[1] for r in _formulas(p, "Calc")]
    assert got == ["=Data!B2", "=Data!B3", "=Data!#REF!", "=Data!B4", "=Data!B5", "=Data!B6"], got


def test_a_real_self_reference_on_another_sheet_is_still_caught(tmp_path):
    """다른 시트 안의 진짜 순환(그 시트 자신을 이름으로 가리킴)은 그대로 잡는다."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Calc"
    ws["B3"] = "=Calc!B4+1"
    p = str(tmp_path / "s.xlsx")
    wb.save(p)
    out = str(tmp_path / "s2.xlsx")
    wb2 = openpyxl.load_workbook(p)
    wb2["Calc"]["B3"] = "=Calc!B3+1"
    wb2.save(out)
    assert xw._self_referencing(out, "Data") == {"xl/worksheets/sheet1.xml!B3"}
    assert xw._self_referencing(p, "Data") == set()


def test_a_3d_reference_is_left_alone_like_excel():
    """Data:Data2!C8 — Excel 은 시트 묶음 참조를 행 삭제로 고치지 않는다(정답지 대조). 끝 시트만 떼어 당겼다."""
    assert xw._rewrite_formula_rows("SUM(Data:Data2!C8)", {3}, "Data2", bare_self=False) == \
        "SUM(Data:Data2!C8)"
    assert xw._rewrite_formula_rows("SUM(Data:Data2!C8)", {3}, "Data", bare_self=False) == \
        "SUM(Data:Data2!C8)"
    assert xw._rewrite_formula_rows("SUM('A b:C d'!C8)", {3}, "C d", bare_self=False) == \
        "SUM('A b:C d'!C8)"
    assert xw._rewrite_formula_rows("Data2!C8+SUM(A1:A9)", {3}, "Data2", bare_self=False) == \
        "Data2!C7+SUM(A1:A9)"
    assert xw._rewrite_formula_rows("SUM(A1:A9)", {3}, "Data2") == "SUM(A1:A8)"


def test_ref_break_question_warns_about_chained_ids():
    from excelmerge import save_guard
    text = save_guard.ref_breaks_text([{"sheet": "E", "cell": "A22", "formula": "=A21+1"}])
    assert "수식 1개" in text and "이를 참조하는 수식에" in text


def test_a_sheet_prefixed_range_end_is_still_pulled_like_excel():
    """범위 끝에 시트 이름이 붙은 꼴(Data!C2:'Data'!C10 · INDEX(…):Data!C10)은 3D 참조가 아니다 — Excel 은 행을
    지우면 끝을 당긴다. 3D 를 가리려던 규칙이 이것까지 글자로 남겨 합계 범위가 한 줄 늘었다(검수 보완 2회차 F5,
    Excel 정답지 대조)."""
    rw = xw._rewrite_formula_rows
    assert rw("SUM(Data!C2:'Data'!C10)", {3}, "Data", bare_self=True) == "SUM(Data!C2:'Data'!C9)"
    assert rw("SUM(Data!C2:Data!C10)", {3}, "Data", bare_self=False) == "SUM(Data!C2:Data!C9)"
    assert rw("SUM('My D'!C2:'My D'!C10)", {3}, "My D", bare_self=False) == "SUM('My D'!C2:'My D'!C9)"
    assert rw("SUM(INDEX(C:C,2):Data!C10)", {3}, "Data", bare_self=True) == "SUM(INDEX(C:C,2):Data!C9)"
    assert rw("SUM(OFFSET(A1,1,0):Data!C10)", {3}, "Data", bare_self=False) == \
        "SUM(OFFSET(A1,1,0):Data!C9)"
    assert rw("SUM(C2:Data!C10)", {3}, "Data", bare_self=True) == "SUM(C2:Data!C9)"
    # 3D 는 그대로
    assert rw("SUM(Data:Data2!C8)", {3}, "Data2", bare_self=False) == "SUM(Data:Data2!C8)"
    assert rw("SUM('A b':Data2!C8)", {3}, "Data2", bare_self=False) == "SUM('A b':Data2!C8)"


def test_recalc_note_warns_about_an_excel_already_in_manual_mode():
    """Excel 의 계산 방식은 Excel 전체에 걸린다 — 수동 계산 통합문서를 먼저 열어 둔 Excel 은 fullCalcOnLoad 를
    따르지 않는다. 자동 계산 저장본의 안내도 그 경우와 F9 를 알린다(검수 보완 2회차 F5)."""
    from excelmerge import save_guard
    assert "열 때 다시 계산됩니다" in save_guard.RECALC_NOTE
    assert "수동 계산" in save_guard.RECALC_NOTE and "F9" in save_guard.RECALC_NOTE
    assert "수동 계산" in save_guard.MANUAL_CALC_NOTE and "F9" in save_guard.MANUAL_CALC_NOTE


# 앞: Excel 로 만든 합성 통합문서의 수식, 뒤: Excel 이 Data 5행을 지운 정답지(검수 보완 3회차 F5).
_ORACLE_3E = {
    ("Data", "E2"): ("SUM(MyStart:'Data'!C10)", "SUM(MyStart:'Data'!C9)"),
    ("Data", "E3"): ("_xlfn.LET(_xlpm.y,C2,SUM(_xlpm.y:'Data'!C10))",
                     "_xlfn.LET(_xlpm.y,C2,SUM(_xlpm.y:'Data'!C9))"),
    ("Data", "E4"): ("SUM(Data!C2:'Data'!C3:C10)", "SUM(Data!C2:'Data'!C3:C9)"),
    ("Other", "A1"): ("SUM(MyStart:'Data'!C10)", "SUM(MyStart:'Data'!C9)"),
    ("Other", "A2"): ("_xlfn.LET(_xlpm.x,Data!C2,SUM(_xlpm.x:'Data'!C10))",
                      "_xlfn.LET(_xlpm.x,Data!C2,SUM(_xlpm.x:'Data'!C9))"),
    ("Other", "A3"): ("SUM(데이터!C2:'데이터'!C10)", "SUM(데이터!C2:'데이터'!C10)"),
    ("Other", "A4"): ("SUM(Data2:데이터!C8)", "SUM(Data2:데이터!C8)"),
    ("Other", "A5"): ("SUM(Data2:Sheet1!C8)", "SUM(Data2:Sheet1!C8)"),
    ("Other", "A6"): ("SUM(Data!C2:'Data'!C10,Data:Data2!C8)", "SUM(Data!C2:'Data'!C9,Data:Data2!C8)"),
    ("Other", "A7"): ("SUM(Data!C2:'Data'!C10)", "SUM(Data!C2:'Data'!C9)"),
    ("Other", "A8"): ("SUM(Data!C2:'Data'!C3:'Data'!C10)", "SUM(Data!C2:'Data'!C3:'Data'!C9)"),
    ("Other", "A9"): ("SUM(KStart:'데이터'!C10)", "SUM(KStart:'데이터'!C10)"),
    ("Other", "A11"): ("SUM(Data:Data2!C8)", "SUM(Data:Data2!C8)"),
    ("Other", "A12"): ("SUM(Data!C2:'Data2'!C10)", "SUM(Data!C2:'Data2'!C10)"),
}


def test_a_defined_name_or_let_variable_before_colon_is_not_a_3d_sheet(tmp_path):
    """':' 앞이 이름 정의(MyStart) · LET 변수(_xlpm.x)면 3D 참조가 아니라 범위 연산이다 — Excel 은 행을 지우면
    끝(Data!C10)을 당긴다. 3D 로 오인해 그대로 두면 합계 범위가 한 줄 늘었다(검수 보완 3회차 F5). 3D 판정은
    통합문서에 있는 시트 이름일 때만 한다. 기대값은 Excel 정답지다."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    for name in ("Other", "Data2", "데이터", "Sheet1"):
        wb.create_sheet(name)
    for s in wb.worksheets:
        for r in range(1, 12):
            s.cell(row=r, column=3, value=r * 10)
    wb.defined_names["MyStart"] = DefinedName("MyStart", attr_text="Data!$C$2")
    wb.defined_names["KStart"] = DefinedName("KStart", attr_text="데이터!$C$2")
    for (sheet, ref), (before, _after) in _ORACLE_3E.items():
        wb[sheet][ref] = "=" + before
    p = str(tmp_path / "e.xlsx")
    wb.save(p)
    xw._write_patches_to_file(p, {}, delete_row_nums={5}, sheet_name="Data", allow_ref_breaks=True)
    out = openpyxl.load_workbook(p)
    got = {k: out[k[0]][k[1]].value for k in _ORACLE_3E}   # Data 의 E2~E4 는 지운 5행 위라 그대로
    want = {k: "=" + after for k, (_b, after) in _ORACLE_3E.items()}
    assert got == want


def test_3d_start_needs_a_real_sheet_name_when_the_sheet_list_is_known():
    rw = xw._rewrite_formula_rows
    names = frozenset({"data", "data2", "sheet1"})
    assert rw("SUM(MyStart:Data!C10)", {3}, "Data", True, names) == "SUM(MyStart:Data!C9)"
    assert rw("_xlfn.LET(_xlpm.x,Data!C2,SUM(_xlpm.x:Data!C10))", {3}, "Data", False, names) == \
        "_xlfn.LET(_xlpm.x,Data!C2,SUM(_xlpm.x:Data!C9))"
    assert rw("SUM(Data2:Sheet1!C8)", {3}, "Sheet1", False, names) == "SUM(Data2:Sheet1!C8)"
    assert rw("SUM(DATA2:Sheet1!C8)", {3}, "Sheet1", False, names) == "SUM(DATA2:Sheet1!C8)"
    assert rw("SUM('A b':Data2!C8)", {3}, "Data2", False, names) == "SUM('A b':Data2!C8)"


def test_a_cell_like_sheet_name_or_an_external_3d_ref_keeps_excel_row_deletion(tmp_path):
    """3D 판정의 두 경계(검수 보완 4회차, 0d5daa6 회귀). 기대값은 Excel 정답지(숨은 Excel 로 Data 5행 삭제)다.
      · 셀 좌표처럼 생긴 시트 이름(Rng3)이 있어도 따옴표 없는 RNG3 는 셀이다 — Excel 은 그런 시트 이름을 늘
        따옴표로 감싼다. 시트 목록만 보고 3D 로 오인하자 범위 끝을 당기지 않아 합계가 한 줄 늘었다.
      · 외부 통합문서의 3D 참조 [1]Foo:Data!C8 은 다른 파일이다 — 첫 시트 Foo 가 지금 통합문서에 없다고 3D 가
        아니라고 보자 'Data!C8' 을 지금 통합문서 참조로 오인해 당겼다."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    for name in ("Rng3", "Q1", "Other"):
        wb.create_sheet(name)
    for s in wb.worksheets:
        for r in range(1, 12):
            s.cell(row=r, column=3, value=r * 10)
    cases = {("Data", "G2"): ("SUM(RNG3:Data!C10)", "SUM(RNG3:Data!C9)"),
             ("Other", "A10"): ("SUM(Q1:Data!C10)", "SUM(Q1:Data!C9)"),
             ("Other", "A11"): ("SUM('Q1':Data!C8)", "SUM('Q1':Data!C8)"),
             ("Other", "A2"): ("SUM([1]Foo:Data!C8)", "SUM([1]Foo:Data!C8)"),
             ("Other", "A3"): ("SUM([1]Data!C2:C10)", "SUM([1]Data!C2:C10)")}
    for (sheet, ref), (before, _after) in cases.items():
        wb[sheet][ref] = "=" + before
    p = str(tmp_path / "c.xlsx")
    wb.save(p)
    xw._write_patches_to_file(p, {}, delete_row_nums={5}, sheet_name="Data", allow_ref_breaks=True)
    out = openpyxl.load_workbook(p)
    got = {k: out[k[0]][k[1]].value for k in cases}
    assert got == {k: "=" + after for k, (_b, after) in cases.items()}


def test_3d_start_cell_like_word_and_external_workbook_unit():
    rw = xw._rewrite_formula_rows
    names = frozenset({"data", "q1", "rng3", "other"})
    assert rw("SUM(Q1:Data!C10)", {5}, "Data", True, names) == "SUM(Q1:Data!C9)"
    assert rw("SUM(RNG3:Data!C10)", {5}, "Data", True, names) == "SUM(RNG3:Data!C9)"
    assert rw("SUM([1]Foo:Data!C8)", {5}, "Data", False, names) == "SUM([1]Foo:Data!C8)"
    assert rw("SUM([1]Q1:Data!C8)", {5}, "Data", False, names) == "SUM([1]Q1:Data!C8)"
    assert rw("SUM(Other:Data!C8)", {5}, "Data", False, names) == "SUM(Other:Data!C8)"
