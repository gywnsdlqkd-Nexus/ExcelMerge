# -*- coding: utf-8 -*-
"""v239 — 오류 칸(#N/A · #REF! …)과 계산 결과가 저장되지 않은 수식. 합성 데이터만 쓴다.

· 오류 칸이 빈 셀로 읽혀 '값이 #REF! 로 깨진 파일' 이 비교 화면에서 빈 셀로, 폴더 비교에서 (양쪽 오류가 다르면)
  같은 파일로 보였다.
· 보고서 생성 도구가 쓴 파일의 수식(결과 없음)은 빈 셀로 읽혀, 수식이 다른 두 파일이 같은 파일로 보이고 병합하면
  묻지 않고 빈 셀이 저장됐다.
"""
import os
import re
import time
import zipfile

import openpyxl
import pytest
from PyQt5.QtCore import QItemSelection, QItemSelectionModel
from PyQt5.QtWidgets import QApplication, QMessageBox

from excelmerge import cell_scan, folder_compare, loaders, native, native_read
from excelmerge import merge_notes as mn
from excelmerge.constants import DIR_A2B, ErrorText
from excelmerge.diff3_engine import SRC_LEFT, SRC_RIGHT, compute_diff3, match_columns3
from excelmerge.diff_engine import (compute_diff, count_dropped_key_rows, match_columns,
                                    usable_col_meta)
from excelmerge.loaders import clear_values_cache, load_values_any, uncached_formulas
from excelmerge.workers import StagedMergeWorker
from native_read_support import err, fnum, fstr, istr, num, raw, write_book
from native_s1_support import need_native

MODES = ["strict", "1", "0"]
KNOWN = ["#DIV/0!", "#N/A", "#NAME?", "#NULL!", "#NUM!", "#REF!", "#VALUE!"]
NEW = ["#SPILL!", "#CALC!", "#GETTING_DATA", "#FIELD!", "#BLOCKED!"]


@pytest.fixture(params=MODES)
def mode(request, monkeypatch):
    if request.param != "0":
        need_native()
    monkeypatch.setenv("EXCELMERGE_NATIVE", request.param)
    return request.param


@pytest.fixture(autouse=True)
def fresh():
    clear_values_cache()
    folder_compare._pair_equal_cache.clear()
    yield
    clear_values_cache()


class E(str):
    """시험용 — 오류 칸."""


class F:
    """시험용 — 수식 칸. value=None 이면 결과 없음."""

    def __init__(self, formula, value=None):
        self.formula, self.value = formula, value


def _cell(r, c, v):
    if isinstance(v, E):
        return err(r, c, v)
    if isinstance(v, F):
        return fstr(r, c, v.value, v.formula) if isinstance(v.value, str) else fnum(r, c, v.value, v.formula)
    return istr(r, c, v) if isinstance(v, str) else num(r, c, v)


def _book(path, sheets):
    """{시트: 행들} 또는 행들(시트 'Data')."""
    sheets = sheets if isinstance(sheets, dict) else {"Data": sheets}
    return write_book(str(path), [
        (name, [_cell(r, c, v) for r, row in enumerate(rows) for c, v in enumerate(row) if v is not None])
        for name, rows in sheets.items()])


def _load(path, sheet="Data"):
    clear_values_cache()
    return load_values_any(path, None, sheet)


def _cell_types(path, sheet="Data"):
    wb = openpyxl.load_workbook(path)
    out = {c.coordinate: (c.data_type, c.value) for row in wb[sheet].iter_rows() for c in row
           if c.value is not None}
    wb.close()
    return out


def _is_err(v, text):
    return type(v) is ErrorText and v == text


# ── 1) 오류 칸 읽기 ──────────────────────────────────────────────────────────

@pytest.mark.parametrize("code", KNOWN)
def test_error_cells_are_read_as_their_text(tmp_path, mode, code):
    p = _book(tmp_path / "invoice.xlsx", [["Item", "Qty"], ["Bolt", E(code)], ["Nut", 3]])
    v = _load(p)
    assert v == [["Item", "Qty"], ["Bolt", code], ["Nut", "3"]]
    assert _is_err(v[1][1], code) and type(v[1][0]) is str


@pytest.mark.parametrize("code", NEW)
def test_newer_error_values_and_dates_read_the_same_on_every_path(tmp_path, monkeypatch, code):
    """calamine 이 모르는 오류값이 있어도 날짜 글자는 다른 파일과 같다."""
    monkeypatch.setenv("EXCELMERGE_NATIVE", "0")
    p = write_book(str(tmp_path / "a.xlsx"), [("Data", [
        istr(0, 0, "Date"), istr(0, 1, "Rate"), num(1, 0, 46023, s=1), err(1, 1, code), err(1, 2, "#REF!")])])
    v = _load(p)
    assert v[1] == ["2026-01-01", code, "#REF!"] and _is_err(v[1][1], code) and _is_err(v[1][2], "#REF!")


def test_all_readers_agree(tmp_path):
    p = _book(tmp_path / "a.xlsx", [["ID", "V", "W"], [1, E("#N/A"), 2], [E("#REF!"), "#N/A", E("#NUM!")]])
    cal = loaders._load_values_calamine(p, "Data")
    opx = loaders._load_values_pass_openpyxl(p, None, "Data")
    assert cal == opx
    assert [[type(x) for x in r] for r in cal] == [[type(x) for x in r] for r in opx]
    nat = need_native().load_values(p, "Data", ErrorText)
    assert nat == cal and [[type(x) for x in r] for r in nat] == [[type(x) for x in r] for r in cal]


def test_error_cell_without_text_is_blank(tmp_path, mode):
    p = write_book(str(tmp_path / "a.xlsx"), [("Data", [
        istr(0, 0, "H"), raw(1, 0, '<c r="A2" t="e"><v></v></c>'), raw(1, 1, '<c r="B2" t="e"/>'), num(1, 2, 1)])])
    assert _load(p)[1] == ["", "", "1"]


def test_scan_handles_prefixes_missing_refs_and_quotes():
    ns = 'xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    pre = (f'<x:worksheet {ns}><x:sheetData><x:row r="2"><x:c r="B2" s="1" t="e"><x:f>1/0</x:f><x:v>#DIV/0!</x:v></x:c>'
           "<x:c t='e' r='C2'><x:v>#N/A</x:v></x:c></x:row></x:sheetData></x:worksheet>").encode()
    assert sorted(cell_scan.error_cells(pre)) == [(1, 1, "#DIV/0!"), (1, 2, "#N/A")]
    bare = (b'<worksheet><sheetData><row><c><v>1</v></c><c t="e"><v>#N/A</v></c></row>'
            b'<row><c><f>A1*2</f></c></row></sheetData></worksheet>')
    assert cell_scan.error_cells(bare) == [(0, 1, "#N/A")]
    assert cell_scan.uncached_formulas(bare) == {(1, 0): ("A1*2", 0, 0)}


def test_text_that_looks_like_an_error_attribute_is_ignored():
    x = b'<worksheet><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>t="e"</t></is></c></row></sheetData></worksheet>'
    assert cell_scan.error_cells(x) == []


# ── 2) 비교 ──────────────────────────────────────────────────────────────────

def _same(a, b, tmp_path):
    clear_values_cache()
    folder_compare._pair_equal_cache.clear()
    da, db = tmp_path / "A", tmp_path / "B"
    for d, p in ((da, a), (db, b)):
        d.mkdir(exist_ok=True)
        with open(p, "rb") as f:
            (d / "x.xlsx").write_bytes(f.read())
    e, = folder_compare.compare_folders(str(da), str(db))
    return e.status in (folder_compare.SAME, folder_compare.VALUES_SAME)     # 값이 같다 — 수식이나 값 종류는 다를 수 있다


@pytest.mark.parametrize("va,vb,same", [
    (E("#N/A"), E("#REF!"), False), (E("#N/A"), None, False), (E("#N/A"), 1, False),
    (E("#N/A"), E("#N/A"), True), (E("#N/A"), "#N/A", True), (E("#SPILL!"), E("#CALC!"), False)])
def test_folder_and_sheet_tabs_report_error_differences(tmp_path, mode, va, vb, same):
    # 모르는 오류값은 네이티브가 거절하고 파이썬이 답한다 — strict 는 거절을 실패로 본다
    if mode == "strict" and "#SPILL!" in (va, vb):
        pytest.skip("strict 는 파이썬으로 넘기지 않는다")
    a = _book(tmp_path / "a.xlsx", [["SKU", "Price"], ["A", va], ["B", 2]])
    b = _book(tmp_path / "b.xlsx", [["SKU", "Price"], ["A", vb], ["B", 2]])
    assert _same(a, b, tmp_path) is same
    clear_values_cache()
    got = native_read.changed_sheets([a, b], ["Data"], native.Scope("t"), 0,
                                     lambda n: _load(a, n) != _load(b, n))
    assert got == (set() if same else {"Data"})


def test_an_error_is_not_a_key_but_its_text_is(tmp_path, mode):
    head = ["Code", "Name"]
    da = _load(_book(tmp_path / "a.xlsx", [head, [E("#N/A"), "x"], ["#REF!", "y"], ["K", "z"]]))
    db = _load(_book(tmp_path / "b.xlsx", [head, ["K", "z"], [E("#N/A"), "w"], ["#REF!", "Y"]]))
    m, _rm = compute_diff(da, db, 0, 0, None)
    keys = [row[0][1:] for row in m]
    assert ("#REF!", "#REF!") in keys and ("K", "K") in keys
    # 오류 칸은 키가 아니므로 키로 짝짓지 않는다. 키가 빈 행처럼 비교에는 남는다.
    assert sorted(k for k in keys if "#N/A" in k) == [("", "#N/A"), ("#N/A", "")]
    assert count_dropped_key_rows(da, db, 0) == 2


def test_an_error_header_does_not_change_column_matching():
    a = [["ID", ErrorText("#REF!"), "V"], ["1", "p", "q"]]
    b = [["ID", ErrorText("#NAME?"), "V"], ["1", "p", "r"]]
    blank = [["ID", "", "V"], ["1", "p", "q"]]
    assert match_columns(a, b, 0) == match_columns(blank, [["ID", "", "V"], ["1", "p", "r"]], 0)


# ── 3) 병합 ──────────────────────────────────────────────────────────────────

def _merge(a, b, sheet="Data"):
    """바뀐 칸을 모두 A → B 로 저장한다."""
    da, db = _load(a, sheet), _load(b, sheet)
    cm = usable_col_meta(match_columns(da, db, 0), 0)
    m, rm = compute_diff(da, db, 0, 0, cm)
    staged = {(r, c): DIR_A2B for r, row in enumerate(m) for c, x in enumerate(row) if x[0] != "same"}
    w = StagedMergeWorker("", b, m, rm, staged, sheet, a, sheet, cm)
    got = []
    w.done.connect(lambda n: got.append(n))
    w.error.connect(lambda e: got.append(e))
    w.run()
    assert got and isinstance(got[0], int), got


@pytest.mark.parametrize("code", ["#REF!", "#DIV/0!", "#SPILL!"])
def test_an_error_is_written_as_an_error_cell(tmp_path, mode, code):
    if mode == "strict" and code == "#SPILL!":
        pytest.skip("strict 는 파이썬으로 넘기지 않는다")
    a = _book(tmp_path / "a.xlsx", [["ID", "V"], [1, E(code)], [2, E(code)]])
    b = _book(tmp_path / "b.xlsx", [["ID", "V"], [1, 5]])
    _merge(a, b)
    with zipfile.ZipFile(b) as z:
        x = z.read("xl/worksheets/sheet1.xml").decode()
    assert x.count('t="e"') == 2 and x.count(f"<v>{code}</v>") == 2
    assert _load(b) == _load(a)


def test_blank_over_an_error_clears_the_cell(tmp_path, mode):
    a = _book(tmp_path / "a.xlsx", [["ID", "V", "W"], [1, None, "x"]])
    b = _book(tmp_path / "b.xlsx", [["ID", "V", "W"], [1, E("#N/A"), "x"]])
    _merge(a, b)
    assert "B2" not in _cell_types(b) and _load(b)[1] == ["1", "", "x"]


def test_text_that_looks_like_an_error_stays_text(tmp_path, mode):
    a = _book(tmp_path / "a.xlsx", [["ID", "V"], [1, "#N/A"], [2, "#REF!"]])
    b = _book(tmp_path / "b.xlsx", [["ID", "V"], [1, 5]])
    _merge(a, b)
    v = _load(b)
    assert v[1:] == [["1", "#N/A"], ["2", "#REF!"]] and type(v[1][1]) is str and type(v[2][1]) is str


def test_csv_text_that_looks_like_an_error_stays_text(tmp_path, monkeypatch):
    need_native()
    monkeypatch.setenv("EXCELMERGE_NATIVE", "1")
    (tmp_path / "a.csv").write_text("ID,V\n1,#N/A\n", encoding="utf-8")
    a = str(tmp_path / "a.csv")
    b = _book(tmp_path / "b.xlsx", [["ID", "V"], [1, "old"]])
    clear_values_cache()
    da, db = load_values_any(a, None, None), load_values_any(b, None, "Data")
    m, rm = compute_diff(da, db, 0, 0, None)
    w = StagedMergeWorker("", b, m, rm, {(1, 1): DIR_A2B}, "Data", a, None, None)
    got = []
    w.done.connect(got.append)
    w.error.connect(got.append)
    w.run()
    assert got == [1]
    assert type(_load(b)[1][1]) is str and _load(b)[1][1] == "#N/A"


def test_the_grid_shows_the_error_text(qapp):
    from PyQt5.QtCore import Qt, QVariant
    from excelmerge.diff_model import DiffTableModel
    m = DiffTableModel("a")
    m.set_preview_data([["ID", ErrorText("#N/A")]])
    got = m.data(m.index(0, 1), Qt.DisplayRole)
    assert type(got) is str and got == "#N/A" and QVariant(got).canConvert(QVariant.String)


# ── 4) 결과가 저장되지 않은 수식 ─────────────────────────────────────────────

def test_uncached_formulas_are_found(tmp_path):
    sheet = [
        num(0, 0, 1), fnum(0, 1, None, "A1*2"), fnum(0, 2, 5, "A1*5"), fstr(0, 3, "", 'IF(A1=1,"","x")'),
        raw(1, 0, '<c r="A2"><f>A1&amp;"x"</f><v></v></c>'), raw(1, 1, '<c r="B2"><f>B1</f><v/></c>'),
        raw(1, 2, '<c r="C2"><f t="shared" ref="C2:C3" si="0">A2+1</f></c>'),
        raw(2, 2, '<c r="C3"><f t="shared" si="0"/></c>'), err(2, 3, "#N/A"),
        raw(3, 0, '<c r="A4" t="str"><f>B9</f><v></v></c>')]
    p = write_book(str(tmp_path / "report.xlsx"), [("Data", sheet)])
    got = {pos: cell_scan.formula_text(pos, f) for pos, f in uncached_formulas(p, "Data").items()}
    assert got == {(0, 1): "A1*2", (1, 0): 'A1&"x"', (1, 1): "B1", (1, 2): "A2+1", (2, 2): "A3+1"}


@pytest.mark.parametrize("writer", ["openpyxl", "raw"])
def test_folder_compare_sees_a_changed_uncached_formula(tmp_path, mode, writer):
    def make(name, formula):
        p = str(tmp_path / name)
        if writer == "raw":
            return _book(p, [["Qty", "Total"], [2, F(formula)]])
        wb = openpyxl.Workbook()
        wb.active.title = "Data"
        wb.active.append(["Qty", "Total"])
        wb.active.append([2, "=" + formula])
        wb.save(p)
        return p
    a, b, c = make("a.xlsx", "A2*10"), make("b.xlsx", "A2*11"), make("c.xlsx", "A2*10")
    assert _load(a) == _load(b)
    assert not _same(a, b, tmp_path)
    assert _same(a, c, tmp_path)
    got = native_read.changed_sheets([a, b, c], ["Data"], native.Scope("t"), 0, lambda n: False)
    assert got == {"Data"}
    assert native_read.changed_sheets([a, c], ["Data"], native.Scope("t"), 0, lambda n: False) == set()


def test_cached_formulas_are_still_compared_by_value(tmp_path, mode):
    a = _book(tmp_path / "a.xlsx", [["Qty", "Total"], [2, F("A2*10", 20)], [3, F('""', "")]])
    b = _book(tmp_path / "b.xlsx", [["Qty", "Total"], [2, F("SUM(A2,18)", 20)], [3, F('T("")', "")]])
    assert _same(a, b, tmp_path)


def test_uncached_formula_against_nothing_or_a_blank_result(tmp_path, mode):
    a = _book(tmp_path / "a.xlsx", [["Q", "T"], [2, F('IF(A2>1,"","x")')], [3, 1]])
    blank = _book(tmp_path / "b.xlsx", [["Q", "T"], [2, F('IF(A2>1,"","x")', "")], [3, 1]])
    none = _book(tmp_path / "c.xlsx", [["Q", "T"], [2, None], [3, 1]])
    assert _same(a, blank, tmp_path)              # 같은 수식 — 한쪽만 계산됐고 결과가 빈 글자다
    assert not _same(a, none, tmp_path)


# ── 5) 안내 문구 · 개수 ──────────────────────────────────────────────────────

def test_effects_split_blanks_and_errors(tmp_path):
    a = _book(tmp_path / "a.xlsx", [["ID", "V"], [1, E("#N/A")], [2, None], [3, E("#REF!")]])
    b = _book(tmp_path / "b.xlsx", [["ID", "V"], [1, "p"], [2, "q"], [3, E("#N/A")]])
    da, db = _load(a), _load(b)
    m, rm = compute_diff(da, db, 0, 0, None)
    eff = mn.merge_effects(m, rm, None, {(r, 1): DIR_A2B for r in (1, 2, 3)}, mn.layout2(DIR_A2B))
    assert (eff.blanks, eff.errors) == (1, 1)
    assert mn.effects_text(eff) == "빈 셀로 대체: 셀 1개 · 오류 값으로 대체: 셀 1개"


def test_formulas_in_new_rows_are_counted():
    m = [[("same", "ID", "ID"), ("same", "T", "T")], [("added", "1", ""), ("added", "20", "")],
         [("added", "2", ""), ("same", "", "")]]
    rm = [(0, 0), (1, None), (2, None)]
    dec = {(1, 0): DIR_A2B, (1, 1): DIR_A2B, (2, 0): DIR_A2B}
    eff = mn.merge_effects(m, rm, None, dec, mn.layout2(DIR_A2B), set(), {DIR_A2B: {(1, 1), (2, 1)}})
    assert eff.formulas == 1 and mn.effects_text(eff) == "값으로 대체: 수식 1개"


def test_three_way_counts_errors_and_new_row_formulas(tmp_path, mode):
    from excelmerge.diff3_workers import write_merge3
    base = [["ID", "V"], [1, "a"], [2, "b"]]
    left = [["ID", "V"], [1, E("#DIV/0!")], [2, "b"], [3, F("1+1", 2)]]
    ps = [_book(tmp_path / f"{n}.xlsx", x) for n, x in (("l", left), ("b", base), ("r", base))]
    data = [_load(p) for p in ps]
    cm = match_columns3(*data, 0)
    m, rm = compute_diff3(*data, 0, 0, cm)[:2]
    dec = {(r, c): SRC_LEFT for r, row in enumerate(m) for c, x in enumerate(row) if x[0] != "same"}
    info = {}
    out = str(tmp_path / "out.xlsx")
    write_merge3(ps[1], out, [("Data", m, rm, cm, dec)], {SRC_LEFT: ps[0], SRC_RIGHT: ps[2]}, info=info)
    assert (info["counts"]["errors"], info["counts"]["blanks"], info["counts"]["formulas"]) == (1, 0, 1)
    assert _cell_types(out)["B2"] == ("e", "#DIV/0!") and _load(out)[3] == ["3", "2"]


# ── 6) 화면 — 상태 안내와 저장 전 확인 ───────────────────────────────────────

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
def ask(monkeypatch):
    class Ask:
        yes, log = False, []

        def of(self, title="계산 결과가 없는 수식"):
            return [t for k, t in self.log if k == title]
    a = Ask()
    a.log = []

    def question(_p, title, text, *args, **_k):
        a.log.append((title, text))
        assert args[-1] == QMessageBox.No
        return QMessageBox.Yes if a.yes or title != "계산 결과가 없는 수식" else QMessageBox.No
    monkeypatch.setattr(QMessageBox, "question", staticmethod(question))
    for kind in ("information", "warning", "critical"):
        monkeypatch.setattr(QMessageBox, kind, staticmethod(
            lambda _p, title, text, *_a, **_k: a.log.append((title, text)) or QMessageBox.Ok))
    return a


@pytest.fixture
def win(qapp, ask):
    from excelmerge.main_window import MainWindow
    w = MainWindow()
    w.show()
    yield w
    ask.yes = True
    w.close()
    w.deleteLater()
    qapp.processEvents()


def _open2(win, a, b):
    v = win.open_file_compare(a, b)
    assert _wait(lambda: v._diff_matrix and v.status.currentMessage().startswith("비교 완료")), \
        v.status.currentMessage()
    return v


def _select(t, cells):
    sel = QItemSelection()
    for r, c in cells:
        sel.select(t.model().index(r, c), t.model().index(r, c))
    t.selectionModel().select(sel, QItemSelectionModel.ClearAndSelect)


ORDERS = [["Order", "Qty", "Total"], [1, 2, 20], [2, 3, 30]]
REPORT = [["Order", "Qty", "Total"], [1, 2, F("B2*10")], [2, 3, F("B3*10")], [3, 4, F("B4*10")]]


def _saved(v):
    return _wait(lambda: not v._saving_now() and not getattr(v, "_save_in_flight", False))


def _stage2(v, cells):
    _select(v.panel_a.table, cells)
    v._stage_selected(DIR_A2B)


def test_two_way_status_and_question(win, ask, tmp_path):
    a, b = _book(tmp_path / "report.xlsx", REPORT), _book(tmp_path / "orders.xlsx", ORDERS)
    before = open(b, "rb").read()
    v = _open2(win, a, b)
    assert "계산 결과가 없는 수식: A 파일 3개(Excel에서 저장한 후 다시 비교하세요)" in v.status.currentMessage()
    # 새 행의 키 칸만 골라도 행 전체가 들어간다 — 양쪽 다 비어 보이는 Total 칸까지 센다
    _stage2(v, [(1, 2), (3, 0)])
    v._save_staged("b")
    q, = ask.of()
    assert "수식 2개" in q and "Data!C2 =B2*10 …" in q and "빈 셀로 저장" in q
    assert not v._saving_now() and open(b, "rb").read() == before
    assert v._staged and "저장 취소됨" in v.status.currentMessage()
    ask.yes = True
    v._save_staged("b")
    assert _saved(v)
    got = _load(b)
    assert got[1] == ["1", "2", ""] and got[3][:2] == ["3", "4"] and got[2] == ["2", "3", "30"]


def test_two_way_cells_of_other_sheets_are_asked_too(win, ask, tmp_path):
    a = _book(tmp_path / "a.xlsx", {"S1": [["ID", "V"], [1, F("1+1")]], "S2": [["ID", "V"], [1, "new"]]})
    b = _book(tmp_path / "b.xlsx", {"S1": [["ID", "V"], [1, 9]], "S2": [["ID", "V"], [1, "old"]]})
    v = _open2(win, a, b)
    _stage2(v, [(1, 1)])
    v.sheet_tabs.setCurrentIndex(v._sheet_names.index("S2"))
    assert _wait(lambda: v._current_sheet == "S2" and v._diff_matrix)
    _stage2(v, [(1, 1)])
    v._save_staged("b")
    q, = ask.of()
    assert "수식 1개" in q and "S1!B2 =1+1" in q


@pytest.mark.parametrize("value", ["", 20])
def test_no_question_for_cached_results(win, ask, tmp_path, value):
    """결과가 빈 글자인 수식은 정상적인 빈 셀이다."""
    a = _book(tmp_path / "a.xlsx", [ORDERS[0], [1, 2, F("B2*10", value)], [2, 3, 30]])
    b = _book(tmp_path / "b.xlsx", [ORDERS[0], [1, 2, 7], [2, 3, 30]])
    v = _open2(win, a, b)
    assert "계산 결과가 없는" not in v.status.currentMessage()
    _stage2(v, [(1, 2)])
    v._save_staged("b")
    assert _saved(v) and ask.of() == []
    assert _load(b)[1][2] == str(value)


def test_uncached_formula_that_is_not_merged_is_not_asked(win, ask, tmp_path):
    a, b = _book(tmp_path / "a.xlsx", REPORT), _book(tmp_path / "b.xlsx", [*ORDERS[:2], [2, 4, 30], [3, 4, 40]])
    v = _open2(win, a, b)
    _stage2(v, [(2, 1)])
    v._save_staged("b")
    assert _saved(v) and ask.of() == []
    assert _load(b)[2] == ["2", "3", "30"], (ask.log, v.status.currentMessage(), v._staged)


@pytest.mark.parametrize("side", ["left", "right"])
def test_three_way_status_and_question(win, ask, tmp_path, side):
    base = ORDERS
    l, r = (REPORT, base) if side == "left" else (base, REPORT)
    ps = [_book(tmp_path / f"{n}.xlsx", x) for n, x in (("l", l), ("b", base), ("r", r))]
    res = str(tmp_path / "res.xlsx")
    v = win.open_merge3(*ps, res)
    assert _wait(lambda: not v._computing and "비교 완료" in v.status.currentMessage())
    assert f"계산 결과가 없는 수식: {'왼쪽' if side == 'left' else '오른쪽'} 3개" in v.status.currentMessage()
    v._clear_decisions()
    _select(v.panel_b.table, [(1, 2), (3, 0)])
    v._stage_selected("l>b" if side == "left" else "r>b")
    v._save()
    assert _wait(lambda: ask.of())                 # 수식 위치를 뒤에서 읽은 다음 묻는다
    q, = ask.of()
    assert "수식 2개" in q and "Data!C2 =B2*10" in q
    assert not v._saving_now()
    assert not os.path.exists(res)
    ask.yes = True
    v._save()
    assert _wait(lambda: not v._saving_now() and os.path.exists(res))
    assert _load(res)[1] == ["1", "2", ""] and _load(res)[3][:2] == ["3", "4"]


def test_two_way_notice_counts_formulas_of_a_new_row(win, ask, tmp_path):
    a = _book(tmp_path / "a.xlsx", [*ORDERS, [3, 7, F("B4*10", 70)]])
    b = _book(tmp_path / "b.xlsx", ORDERS)
    v = _open2(win, a, b)
    _stage2(v, [(3, 0)])
    assert _wait(lambda: v._formula_flags["a"] is not None and v._formula_flags["b"] is not None)
    assert "값으로 대체: 수식 1개" in v.status.currentMessage()
    v._save_staged("b")
    assert _saved(v) and ask.of() == []
    assert any("값으로 대체: 수식 1개" in t for t in ask.of("저장 완료"))
    assert _cell_types(b)["C4"] == ("n", 70)


def test_three_way_notice_counts_formulas_of_a_new_row(win, ask, tmp_path):
    left = [*ORDERS, [3, 7, F("B4*10", 70)]]
    ps = [_book(tmp_path / f"{n}.xlsx", x) for n, x in (("l", left), ("b", ORDERS), ("r", ORDERS))]
    v = win.open_merge3(*ps, str(tmp_path / "res.xlsx"))
    assert _wait(lambda: not v._computing and "비교 완료" in v.status.currentMessage())
    v._clear_decisions()
    _select(v.panel_b.table, [(3, 0)])
    assert _wait(lambda: v._formulas.get("Data"))
    v._stage_selected("l>b")
    assert "값으로 대체: 수식 1개" in v.status.currentMessage()


# ── 7) 뒤에서 읽는 동안의 저장 ───────────────────────────────────────────────

def test_reading_the_sheet_xml_does_not_hold_the_file(tmp_path, monkeypatch):
    """Windows 는 읽는 중인 파일을 바꾸지 못한다 — 압축을 푸는 동안 파일을 열어 두지 않는다."""
    p, new = _book(tmp_path / "a.xlsx", REPORT), _book(tmp_path / "new.xlsx", ORDERS)
    real, done = loaders.zlib.decompress, []

    def swap(*args):
        os.replace(new, p)
        done.append(1)
        return real(*args)
    monkeypatch.setattr(loaders.zlib, "decompress", swap)
    assert len(cell_scan.uncached_formulas(loaders._sheet_xml(p, "Data"))) == 3 and done == [1]


def test_save_waits_for_a_short_read(tmp_path):
    import threading
    from excelmerge.xlsx_writer import replace_file
    src, dst = tmp_path / "new", tmp_path / "old"
    src.write_bytes(b"new")
    dst.write_bytes(b"old")
    f = open(dst, "rb")
    threading.Timer(0.3, f.close).start()
    replace_file(str(src), str(dst))
    assert dst.read_bytes() == b"new" and not src.exists()


@pytest.mark.skipif(os.name != "nt", reason="Windows 만 막는다")
def test_save_reports_a_file_that_stays_open(tmp_path):
    from excelmerge.xlsx_writer import replace_file
    src, dst = tmp_path / "new", tmp_path / "old"
    src.write_bytes(b"new")
    dst.write_bytes(b"old")
    with open(dst, "rb"):
        with pytest.raises(PermissionError):
            replace_file(str(src), str(dst), timeout=0.2)
    assert dst.read_bytes() == b"old"


# ── 8) 시트가 많은 파일 · 통합문서 모양 ──────────────────────────────────────

def test_many_sheets_do_not_reread_the_workbook_for_each_sheet(tmp_path, mode, monkeypatch):
    """시트마다 통합문서 목록을 다시 읽어 시트 250개 파일의 폴더 비교가 4배 느려졌다."""
    rows = {f"Store {i}": [["SKU", "Stock"], ["A-1", i], ["A-2", E("#N/A")]] for i in range(40)}
    a = _book(tmp_path / "a.xlsx", rows)
    b = write_book(str(tmp_path / "b.xlsx"), [
        (n, [*(_cell(r, c, v) for r, row in enumerate(x) for c, v in enumerate(row)), raw(5, 0, '<c r="A6"/>')])
        for n, x in rows.items()])
    opened, real = [], zipfile.ZipFile

    class Counted(real):
        def __init__(self, *args, **kw):
            opened.append(1)
            super().__init__(*args, **kw)
    monkeypatch.setattr(loaders.zipfile, "ZipFile", Counted)
    assert folder_compare.content_equal(a, b)
    assert len(opened) <= 6


@pytest.mark.parametrize("change", ["prefix", "strict", "absolute", "case", "stored"])
def test_sheets_are_found_in_unusual_packages(tmp_path, monkeypatch, change):
    monkeypatch.setenv("EXCELMERGE_NATIVE", "0")
    src = _book(tmp_path / "src.xlsx", {"First": [["x"]], "Größe & Co": [["ID", "V"], [1, E("#REF!")], [2, F("A1*2")]]})
    out = str(tmp_path / "out.xlsx")
    ns = b"http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    strict = {ns: b"http://purl.oclc.org/ooxml/spreadsheetml/main",
              b"http://schemas.openxmlformats.org/officeDocument/2006/relationships":
              b"http://purl.oclc.org/ooxml/officeDocument/relationships"}
    with zipfile.ZipFile(src) as zi, zipfile.ZipFile(
            out, "w", zipfile.ZIP_STORED if change == "stored" else zipfile.ZIP_DEFLATED) as zo:
        for n in zi.namelist():
            d = zi.read(n)
            if change == "prefix" and n == "xl/workbook.xml":
                d = re.sub(rb"<(/?)(workbook|sheets|sheet)\b", rb"<\1x:\2", d).replace(b"xmlns=", b"xmlns:x=")
            elif change == "strict":
                for old, new in strict.items():
                    d = d.replace(old, new)
            elif change == "absolute" and n.endswith("workbook.xml.rels"):
                d = d.replace(b'Target="worksheets/', b'Target="/xl/worksheets/')
            elif change == "case" and n.startswith("xl/worksheets/"):
                n = n.replace("sheet2", "Sheet2")
            zo.writestr(n, d)
    assert cell_scan.error_cells(loaders._sheet_xml(out, "Größe & Co")) == [(1, 1, "#REF!")]
    assert set(uncached_formulas(out, "Größe & Co")) == {(2, 1)}
    assert loaders._sheet_xml(out, "nowhere") is None
    assert cell_scan.error_cells(loaders._sheet_xml(out)) == []


def test_a_file_replaced_between_reads_is_found_again(tmp_path, monkeypatch):
    """찾아 둔 시트 위치가 지금 파일과 맞지 않으면 다시 찾는다."""
    p = _book(tmp_path / "a.xlsx", {"Pad": [["x" * 500]], "Data": REPORT})
    old = loaders._sheet_info(p, "Data")
    _book(tmp_path / "a.xlsx", {"Data": REPORT})
    real = loaders._sheet_info
    monkeypatch.setattr(loaders, "_sheet_info", lambda *a, fresh=False: real(*a, fresh=True) if fresh else old)
    assert len(uncached_formulas(p, "Data")) == 3
