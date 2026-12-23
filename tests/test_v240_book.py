# -*- coding: utf-8 -*-
"""v240 — 통합문서 안의 다른 내용과 어긋나는 저장. 합성 데이터만 쓴다.

· 표의 요약 행 글자를 병합하면 표의 totalsRowLabel 이 예전 글자로 남아 Excel 이 파일 복구를 요구했다.
· 행을 지우면 차트 · 피벗 테이블 원본 · 스파크라인이 다른 행을 가리키는데 아무 안내가 없었다.
· 배열 수식의 결과 칸(첫 칸이 아닌 칸)에 병합한 값은 Excel 이 열 때 다시 계산해 사라지는데 안내가 없었다.
· 3파일에서 자동 병합이나 첫 준비 때 '값으로 대체: 수식 N개' 가 빠졌다.
"""
import datetime
import os
import re
import time
import zipfile

import openpyxl
import pytest
from lxml import etree
from openpyxl.chart import BarChart, Reference
from openpyxl.worksheet.table import Table
from PyQt5.QtCore import QItemSelection, QItemSelectionModel
from PyQt5.QtWidgets import QApplication, QMessageBox

from excelmerge import cell_scan, diff3_view, loaders, row_shift, save_guard
from excelmerge import merge_notes as mn
from excelmerge.constants import DIR_A2B, DIR_B2A
from excelmerge.diff3_engine import SRC_LEFT, SRC_RIGHT, compute_diff3, match_columns3
from excelmerge.diff3_workers import write_merge3
from excelmerge.diff_engine import compute_diff, match_columns, usable_col_meta
from excelmerge.loaders import clear_values_cache, load_values_any
from excelmerge.workers import StagedMergeWorker
from excelmerge.xlsx_writer import RefBreaksError, SaveRisks, _write_patches_to_file

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


@pytest.fixture(autouse=True)
def fresh():
    clear_values_cache()
    yield
    clear_values_cache()


def _wait(pred, timeout=20.0):
    app = QApplication.instance()
    end = time.time() + timeout
    while time.time() < end:
        app.processEvents()
        if pred():
            return True
        time.sleep(0.005)
    return bool(pred())


# ── 합성 파일 ────────────────────────────────────────────────────────────────

def _xlsx(path, sheets, build=None):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, rows in (sheets if isinstance(sheets, dict) else {"Data": sheets}).items():
        ws = wb.create_sheet(name)
        for r in rows:
            ws.append(r)
    if build:
        build(wb)
    wb.save(str(path))
    return str(path)


def _edit(path, edits=None, add=None):
    """edits = {부품: (찾을 글자, 바꿀 글자)}, add = {새 부품: 내용}."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    for name, (old, new) in (edits or {}).items():
        assert old.encode() in parts[name], (name, old)
        parts[name] = parts[name].replace(old.encode(), new.encode(), 1)
    parts.update({n: x.encode() for n, x in (add or {}).items()})
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in parts.items():
            z.writestr(n, d)
    return path


def _part(path, name):
    with zipfile.ZipFile(path) as z:
        return z.read(name)


def _rows(path, sheet="Data"):
    clear_values_cache()
    return load_values_any(path, None, sheet)


SHOP = [["Item", "Price", "Qty"], ["Tea", 3, 10], ["Milk", 2, 20], ["Jam", 5, 30], ["Total", None, 60]]


def _table(name, ref, columns, totals=1):
    """columns = [(머리글, {속성})]. totals=0 이면 요약 행이 꺼진 표."""
    t = Table(displayName=name, ref=ref)
    t._initialise_columns()
    for col, (head, attrs) in zip(t.tableColumns, columns):
        col.name = head
        for k, v in attrs.items():
            setattr(col, k, v)
    if totals:
        t.totalsRowCount = 1
        first, last = ref.split(":")
        t.autoFilter.ref = f"{first}:{re.sub('[0-9]+', '', last)}{int(re.sub('[A-Z]+', '', last)) - 1}"
    else:
        t.totalsRowShown = False
    return t


def _shop(path, label="Total", **kw):
    def build(wb):
        ws = wb["Data"]
        ws["A5"], ws["C5"] = label, "=SUBTOTAL(109,Shop[Qty])"
        ws.add_table(_table("Shop", "A1:C5", [("Item", {"totalsRowLabel": label}), ("Price", {}),
                                               ("Qty", {"totalsRowFunction": "sum"})], **kw))
    return _xlsx(path, SHOP, build)


def _totals(path, part="xl/tables/table1.xml"):
    """[(글자, 함수, 수식이 있나)] — 표의 요약 속성."""
    root = etree.fromstring(_part(path, part))
    return [(c.get("totalsRowLabel"), c.get("totalsRowFunction"), c.find("m:totalsRowFormula", NS) is not None)
            for c in root.iterfind(".//m:tableColumn", NS)]


def _check_totals(path, sheet="Data", part="xl/tables/table1.xml"):
    """Excel 이 복구를 요구하지 않는 조건 — 요약 글자는 칸의 글자와 같고, 함수가 있는 칸에는 수식이 있다."""
    root = etree.fromstring(_part(path, part))
    ws = openpyxl.load_workbook(path)[sheet]
    row = ws[root.get("ref")][-1]
    for cell, col in zip(row, root.iterfind(".//m:tableColumn", NS)):
        label = col.get("totalsRowLabel")
        if label is not None:
            text = re.sub("_x([0-9A-Fa-f]{4})_", lambda m: chr(int(m.group(1), 16)), label)
            assert cell.value == text, (cell.coordinate, cell.value, label)
        elif cell.value is not None and not str(cell.value).startswith("="):
            raise AssertionError(f"{cell.coordinate} 의 값이 표에 없습니다: {cell.value!r}")   # 숫자여도 열리지 않는다
        if col.get("totalsRowFunction"):
            assert str(cell.value).startswith("="), (cell.coordinate, cell.value)


# ── 1) 표의 요약 행 ──────────────────────────────────────────────────────────

@pytest.mark.parametrize("text, label", [
    ("Sum", "Sum"), ("합계 & <평균>", "합계 & <평균>"), (" 小計 ", " 小計 "), ("Grand\nTotal", "Grand_x000a_Total"),
])
def test_totals_label_follows_the_written_text(tmp_path, text, label):
    p = _shop(tmp_path / "t.xlsx")
    _write_patches_to_file(p, {"A5": text}, sheet_name="Data")
    assert _totals(p) == [(label, None, False), (None, None, False), (None, "sum", False)]
    _check_totals(p)


@pytest.mark.parametrize("value, label", [("", None), ("250", "250"), ("1.5", "1.5"), ("TRUE", "TRUE"),
                                          ("2026-01-02", "2026-01-02")])
def test_a_label_cell_is_text_even_for_a_number(tmp_path, value, label):
    """요약 행의 고정값은 Excel 도 글자로 저장한다. 숫자 칸으로 쓰면 Excel 이 파일을 열지 못했다."""
    p = _shop(tmp_path / "t.xlsx")
    _write_patches_to_file(p, {"A5": value}, sheet_name="Data")
    assert _totals(p)[0] == (label, None, False)
    assert openpyxl.load_workbook(p)["Data"]["A5"].value == label
    _check_totals(p)


@pytest.mark.parametrize("value, label", [("61", "61"), ("없음", "없음"), ("", None)])
def test_a_function_cell_that_becomes_a_value(tmp_path, value, label):
    p = _shop(tmp_path / "t.xlsx")
    _write_patches_to_file(p, {"C5": value}, sheet_name="Data")
    assert _totals(p) == [("Total", None, False), (None, None, False), (label, None, False)]
    _check_totals(p)


def test_a_custom_totals_formula_is_removed_with_its_cell(tmp_path):
    p = _shop(tmp_path / "t.xlsx")
    xml = _part(p, "xl/tables/table1.xml").decode()
    m = re.search(r'<tableColumn [^>]*name="Qty"[^>]*/>', xml)
    _edit(p, {"xl/tables/table1.xml": (m.group(0), m.group(0).replace('"sum"', '"custom"').replace(
        "/>", "><totalsRowFormula>SUM(Shop[Qty])*2</totalsRowFormula></tableColumn>"))})
    assert _totals(p)[2] == (None, "custom", True)
    _write_patches_to_file(p, {"C5": "120"}, sheet_name="Data")
    assert _totals(p)[2] == ("120", None, False)


def test_untouched_totals_keep_the_part_byte_for_byte(tmp_path):
    p = _shop(tmp_path / "t.xlsx")
    before = _part(p, "xl/tables/table1.xml")
    _write_patches_to_file(p, {"B2": "4"}, sheet_name="Data")
    assert _part(p, "xl/tables/table1.xml") == before


def test_a_hidden_totals_row_keeps_its_saved_settings(tmp_path):
    """요약 행을 꺼 두어도 Excel 은 속성을 남긴다. 표의 마지막 행은 데이터라 글자가 달라도 된다."""
    p = _shop(tmp_path / "t.xlsx", totals=0)
    before = _part(p, "xl/tables/table1.xml")
    _write_patches_to_file(p, {"A5": "Honey", "C5": "7"}, sheet_name="Data")
    assert _part(p, "xl/tables/table1.xml") == before


def test_only_the_table_that_owns_the_cell_changes(tmp_path):
    def build(wb):
        ws = wb["Data"]
        ws.add_table(_table("Left", "A1:B4", [("City", {"totalsRowLabel": "Sum"}), ("Pop", {})]))
        ws.add_table(_table("Right", "D1:E3", [("River", {"totalsRowLabel": "Sum"}), ("Km", {})]))
    p = _xlsx(tmp_path / "t.xlsx", [["City", "Pop", None, "River", "Km"], ["Oslo", 7, None, "Elbe", 1094],
                                    ["Bern", 1, None, "Sum", None], ["Sum", None]], build)
    before = _part(p, "xl/tables/table1.xml")
    _write_patches_to_file(p, {"D3": "All rivers"}, sheet_name="Data")
    assert _part(p, "xl/tables/table1.xml") == before
    assert _totals(p, "xl/tables/table2.xml")[0][0] == "All rivers"
    _check_totals(p, part="xl/tables/table2.xml")


def test_totals_label_with_rows_removed_above(tmp_path):
    p = _shop(tmp_path / "t.xlsx")
    _write_patches_to_file(p, {"A5": "Sum"}, delete_row_nums={3}, sheet_name="Data")
    assert etree.fromstring(_part(p, "xl/tables/table1.xml")).get("ref") == "A1:C4"
    assert _totals(p)[0][0] == "Sum"
    _check_totals(p)


def test_removing_the_totals_row_itself_clears_the_settings(tmp_path):
    p = _shop(tmp_path / "t.xlsx")
    _write_patches_to_file(p, {"A5": "Sum"}, delete_row_nums={5}, sheet_name="Data")
    root = etree.fromstring(_part(p, "xl/tables/table1.xml"))
    assert (root.get("ref"), root.get("totalsRowCount")) == ("A1:C4", None)
    assert _totals(p) == [(None, None, False)] * 3


@pytest.mark.parametrize("value", [250, 1.5, True, datetime.date(2026, 1, 2)])
def test_a_typed_source_cell_becomes_totals_text(tmp_path, value):
    """받아 오는 파일의 칸이 숫자 · 날짜 · 참거짓이어도 요약 행에는 글자로 쓴다."""
    a, b = _shop(tmp_path / "a.xlsx"), _shop(tmp_path / "b.xlsx")
    wb = openpyxl.load_workbook(a)
    wb["Data"]["A5"] = value
    wb.save(a)
    got, _w = _merge2(a, b, key_col=-1)
    assert got == ("done", 1)
    assert _totals(b)[0][0] == openpyxl.load_workbook(b)["Data"]["A5"].value
    assert _totals(b)[0][0]
    _check_totals(b)


def test_two_way_merge_of_a_totals_label(tmp_path):
    a, b = _shop(tmp_path / "a.xlsx", "Sum"), _shop(tmp_path / "b.xlsx", "Total")
    got, _w = _merge2(a, b, key_col=-1)
    assert got == ("done", 1)
    assert _totals(b)[0][0] == "Sum"
    _check_totals(b)


# ── 2) 행 삭제에 맞춰 옮기지 못하는 범위 ─────────────────────────────────────

SALES = [["Month", "Amount"], *[[f"M{i}", i * 10] for i in range(1, 9)]]


def _chart(ws, rows, cols=(2, 2)):
    c = BarChart()
    c.add_data(Reference(ws, min_col=cols[0], max_col=cols[1], min_row=rows[0], max_row=rows[1]))
    return c


def _spark(path, sheet_part, items):
    """시트 끝에 스파크라인을 넣는다 — items = [(데이터 범위, 놓인 칸)]."""
    body = "".join(f"<x14:sparkline><xm:f>{f}</xm:f><xm:sqref>{at}</xm:sqref></x14:sparkline>" for f, at in items)
    return _edit(path, {sheet_part: ("</worksheet>", (
        '<extLst><ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" '
        'uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"><x14:sparklineGroups '
        'xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:sparklineGroup>'
        f"<x14:sparklines>{body}</x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>"
        "</worksheet>"))})


def _pivot(path, source):
    ct = 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml'
    return _edit(path, {
        "[Content_Types].xml": ("</Types>", f'<Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" '
                                            f'ContentType="{ct}"/></Types>'),
        "xl/_rels/workbook.xml.rels": ("</Relationships>", (
            '<Relationship Id="rIdPv" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
            'pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.xml"/></Relationships>')),
    }, {"xl/pivotCache/pivotCacheDefinition1.xml": (
        '<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<cacheSource type="worksheet">{source}</cacheSource><cacheFields count="0"/></pivotCacheDefinition>')})


def _unmoved(path, rows, sheet="Data", **kw):
    info = {}
    _write_patches_to_file(path, {}, delete_row_nums=rows, sheet_name=sheet, info=info,
                           out_path=path + ".out.xlsx", **kw)
    return sorted(u[0] for u in info["unmoved"])


@pytest.mark.parametrize("place", ["same", "other", "chartsheet"])
@pytest.mark.parametrize("rows, hit", [({3}, True), ({9}, True), ({10}, False)])
def test_a_chart_below_a_removed_row_is_reported(tmp_path, place, rows, hit):
    def build(wb):
        c = _chart(wb["Data"], (2, 9))
        if place == "chartsheet":
            wb.create_chartsheet("Graph").add_chart(c)
        else:
            wb["Data" if place == "same" else "Report"].add_chart(c, "H12")
    p = _xlsx(tmp_path / "c.xlsx", {"Data": [*SALES, ["note", None]], "Report": [["x"]]}, build)
    assert _unmoved(p, rows) == (["chart"] if hit else [])


def test_a_chart_of_another_sheet_or_above_is_not_reported(tmp_path):
    def build(wb):
        wb["Data"].add_chart(_chart(wb["Budget 2026"], (2, 9)), "H2")     # 다른 시트의 같은 행
        wb["Data"].add_chart(_chart(wb["Data"], (2, 4)), "H20")           # 지우는 행보다 위
    p = _xlsx(tmp_path / "c.xlsx", {"Data": SALES, "Budget 2026": SALES}, build)
    assert _unmoved(p, {7}) == []
    assert _unmoved(p, {7}, sheet="Budget 2026") == ["chart"]


def test_a_chart_on_a_defined_name_moves_with_the_name(tmp_path):
    from openpyxl.workbook.defined_name import DefinedName
    p = _xlsx(tmp_path / "c.xlsx", {"Data": SALES}, lambda wb: (
        wb.defined_names.add(DefinedName("Amounts", attr_text="Data!$B$2:$B$9")),
        wb["Data"].add_chart(_chart(wb["Data"], (2, 9)), "H2")))
    chart = _part(p, "xl/charts/chart1.xml").decode()
    ref = re.search(r"<(?:c:)?f>([^<]+)</", chart).group(1)
    _edit(p, {"xl/charts/chart1.xml": (ref, "Data!Amounts")})
    assert _unmoved(p, {3}) == []


@pytest.mark.parametrize("source, hit", [
    ('<worksheetSource ref="A1:B9" sheet="Data"/>', True),
    ('<worksheetSource ref="A1:B9" sheet="data"/>', True),
    ('<worksheetSource ref="A1:B2" sheet="Data"/>', False),
    ('<worksheetSource ref="A1:B9" sheet="Other"/>', False),
    ('<worksheetSource name="SalesTable"/>', False),
    ('<consolidation><rangeSets count="1"><rangeSet ref="A1:B9" sheet="Data"/></rangeSets></consolidation>', True),
])
def test_a_pivot_source_is_reported(tmp_path, source, hit):
    p = _pivot(_xlsx(tmp_path / "p.xlsx", {"Data": SALES, "Other": SALES}), source)
    assert _unmoved(p, {3}) == (["pivot"] if hit else [])


def test_sparklines_are_reported_one_by_one(tmp_path):
    p = _xlsx(tmp_path / "s.xlsx", {"Data": SALES, "Board": [["x"]]})
    _spark(p, "xl/worksheets/sheet2.xml", [("Data!B2:B9", "A2"), ("Data!B2:B3", "A3"), ("Board!B2:B9", "A4")])
    assert _unmoved(p, {5}) == ["sparkline"]
    assert _unmoved(p, {2}) == ["sparkline"] * 2
    q = _xlsx(tmp_path / "own.xlsx", {"Data": SALES})
    _spark(q, "xl/worksheets/sheet1.xml", [("Data!A2:B2", "D2"), ("Data!A8:B8", "D8")])
    assert _unmoved(q, {5}) == ["sparkline"]                 # 놓인 칸과 데이터가 지우는 행 아래인 것만


def test_a_sparkline_range_without_a_sheet_name_is_its_own_sheet(tmp_path):
    for sheet, hit in (("sheet1", ["sparkline"]), ("sheet2", [])):
        p = _xlsx(tmp_path / f"{sheet}.xlsx", {"Data": SALES, "Board": SALES})
        _spark(p, f"xl/worksheets/{sheet}.xml", [("B2:B9", "D1")])
        assert _unmoved(p, {5}) == hit


def test_saving_without_removed_rows_never_looks(tmp_path, monkeypatch):
    p = _xlsx(tmp_path / "c.xlsx", SALES, lambda wb: wb["Data"].add_chart(_chart(wb["Data"], (2, 9)), "H2"))
    monkeypatch.setattr(row_shift, "unmoved_ranges", lambda *a: pytest.fail("읽지 않아야 한다"))
    monkeypatch.setattr(row_shift, "unmoved_sparklines", lambda *a: pytest.fail("읽지 않아야 한다"))
    _write_patches_to_file(p, {"B2": "1"}, sheet_name="Data")


def _merge2(a, b, pick=lambda r, c, m, rm: True, key_col=0, extra=(), **kw):
    def diff(sheet):
        da, db = _rows(a, sheet), _rows(b, sheet)
        cm = usable_col_meta(match_columns(da, db, 0), key_col)
        m, rm = compute_diff(da, db, key_col, 0, cm)
        return m, rm, {(r, c): DIR_A2B for r, row in enumerate(m) for c, x in enumerate(row)
                       if x[0] != "same" and pick(r, c, m, rm)}, cm
    m, rm, staged, cm = diff("Data")
    jobs = [(em, er, es, name, ec) for name in extra for em, er, es, ec in [diff(name)]]
    w = StagedMergeWorker("", b, m, rm, staged, "Data", a, "Data", cm, jobs, **kw)
    got = []
    w.done.connect(lambda n: got.append(("done", n)))
    w.error.connect(lambda e: got.append(("error", e)))
    w.ref_breaks.connect(lambda x: got.append(("ask", x)))
    w.run()
    assert len(got) == 1
    return got[0], w


def _with_chart(path, sheets, formula=None):
    def build(wb):
        ws = wb["Data"]
        ws.add_chart(_chart(ws, (2, ws.max_row)), "H2")
        if formula:
            ws["D1"] = formula
    return _xlsx(path, sheets, build)


def test_two_way_asks_once_about_references_and_ranges(tmp_path):
    a = _xlsx(tmp_path / "a.xlsx", [r for r in SALES if r[0] != "M3"])
    b = _with_chart(tmp_path / "b.xlsx", SALES, "=B4*2")
    before = open(b, "rb").read()
    gone = lambda r, c, m, rm: rm[r][0] is None
    (kind, risks), _w = _merge2(a, b, gone)
    assert kind == "ask" and len(risks) == 1 and [u[0] for u in risks.unmoved] == ["chart"]
    text = save_guard.ref_breaks_text(risks)
    assert "수식 1개에 #REF!" in text and "차트 1개의 범위" in text
    assert text.count("계속 저장하시겠습니까?") == 1 and "—" not in text
    assert open(b, "rb").read() == before
    got, w = _merge2(a, b, gone, allow_ref_breaks=True)
    assert got[0] == "done" and [r[0] for r in _rows(b)] == ["Month", "M1", "M2", "M4", "M5", "M6", "M7", "M8"]
    assert "차트 1개의 범위는 조정되지 않았습니다" in save_guard.unmoved_note(w)


def test_two_way_several_sheets_ask_before_writing_anything(tmp_path):
    rest = [r for r in SALES if r[0] != "M3"]
    a = _xlsx(tmp_path / "a.xlsx", {"Data": rest, "More": rest})
    b = _with_chart(tmp_path / "b.xlsx", {"Data": SALES, "More": SALES})
    before = open(b, "rb").read()
    (kind, risks), _w = _merge2(a, b, extra=("More",))
    assert kind == "ask" and not len(risks) and len(risks.unmoved) == 1
    assert open(b, "rb").read() == before


def test_two_way_does_not_ask_when_nothing_is_affected(tmp_path):
    a = _with_chart(tmp_path / "a.xlsx", SALES[:5])
    b = _xlsx(tmp_path / "b.xlsx", SALES, lambda wb: wb["Data"].add_chart(_chart(wb["Data"], (2, 4)), "H2"))
    got, w = _merge2(a, b)
    assert got[0] == "done" and save_guard.unmoved_note(w) == ""


# ── 3) 배열 수식 ─────────────────────────────────────────────────────────────

def _array(path, values, formula="A2:A5*10", ref="B2:B5", head="B2"):
    """values 의 첫 칸(head)에 여러 칸 배열 수식을 넣는다. 나머지 칸은 결과 값만 있다."""
    p = _xlsx(path, values)
    xml = _part(p, "xl/worksheets/sheet1.xml").decode()
    cell = re.search(rf'<c r="{head}"[^>]*>', xml).group(0)
    return _edit(p, {"xl/worksheets/sheet1.xml": (cell, f'{cell}<f t="array" ref="{ref}">{formula}</f>')})


GRID = [["Seat", "Score", "Memo"], [1, 10, "a"], [2, 20, "b"], [3, 30, "c"], [4, 40, "d"], [5, 7, "e"]]


def _grid(**changes):
    rows = [list(r) for r in GRID]
    for at, v in changes.items():
        rows[int(at[1:]) - 1][ord(at[0]) - 65] = v
    return rows


@pytest.mark.parametrize("xml, want", [
    ('<c r="B2"><f t="array" ref="B2:B5">A2:A5*2</f></c>', [(1, 1, 4, 1)]),
    ("<c r='B2'><f aca='1' ref='B2:C5' t='array'/></c>", [(1, 1, 4, 2)]),
    ('<x:c r="AA2"><x:f t="array" ref="AA2:AB3">1</x:f></x:c>', [(1, 26, 2, 27)]),
    ('<c r="C3"><f t="dataTable" ref="C3:E9" dt2D="1" r1="A1" r2="A2"/></c>', [(2, 2, 8, 4)]),
    ('<c r="B2"><f t="array" ref="B2">SUM(A1)</f></c>', []),
    ('<c r="B2"><f t="shared" ref="B2:B5" si="0">A2</f></c>', []),
    ('<c r="B2" t="str"><v>array</v></c>', []),
])
def test_array_ranges_are_read(xml, want):
    data = f"<worksheet><sheetData><row r='2'>{xml}</row></sheetData></worksheet>".encode()
    assert cell_scan.array_ranges(data) == want


def test_array_ranges_come_with_the_comparison(tmp_path, monkeypatch):
    p = _array(tmp_path / "g.xlsx", GRID)
    assert loaders.array_ranges(p, "Data", scan=False) == []
    loaders.uncached_formulas(p, "Data")                      # 비교가 뒤에서 읽는 자리
    assert loaders.array_ranges(p, "Data", scan=False) == [(1, 1, 4, 1)]
    assert loaders.array_ranges(str(tmp_path / "none.csv")) == []


def test_array_ranges_outlive_a_save_and_follow_the_file(tmp_path):
    """저장이 값 캐시를 비워도 준비 안내의 배열 수식 셀 수가 빠지지 않는다."""
    p = _array(tmp_path / "g.xlsx", GRID)
    loaders.uncached_formulas(p, "Data")
    clear_values_cache()
    assert loaders.array_ranges(p, "Data", scan=False) == [(1, 1, 4, 1)]
    _xlsx(p, GRID)
    os.utime(p, (1, 1))
    assert loaders.array_ranges(p, "Data", scan=False) == [] == loaders.array_ranges(p, "Data")


def test_a_merged_result_cell_is_asked_about(tmp_path):
    a = _xlsx(tmp_path / "a.xlsx", _grid(B3=99, C2="z"))
    b = _array(tmp_path / "b.xlsx", GRID)
    before = open(b, "rb").read()
    (kind, risks), _w = _merge2(a, b)
    assert kind == "ask" and risks.lost == ["Data!B3"] and not len(risks)
    text = save_guard.ref_breaks_text(risks)
    assert "배열 수식의 결과 셀 1개는 Excel에서 다시 계산되어 병합한 값이 유지되지 않습니다." in text
    assert "Data!B3" in text and open(b, "rb").read() == before
    # 첫 칸의 값이 같으면 준비할 수 없다 — 할 수 없는 일(모든 셀을 함께 병합)을 권하지 않는다
    assert "함께 병합" not in text and "Excel에서 계산 결과를 확인하세요." in text
    assert _merge2(a, b, allow_ref_breaks=True)[0] == ("done", 2)


@pytest.mark.parametrize("changes", [
    {"B2": 1, "B3": 2, "B4": 3, "B5": 4},       # 배열 전체
    {"B2": 1},                                   # 첫 칸만 — 준비 안내에만 적는다
    {"B6": 1, "C3": "q"},                        # 배열 밖
])
def test_no_question_when_the_merged_values_stay(tmp_path, changes):
    a = _xlsx(tmp_path / "a.xlsx", _grid(**changes))
    b = _array(tmp_path / "b.xlsx", GRID)
    assert _merge2(a, b)[0] == ("done", len(changes))
    assert "<f" not in _part(b, "xl/worksheets/sheet1.xml").decode() or "B2" not in changes


def test_one_question_covers_every_reason(tmp_path):
    b = _array(tmp_path / "b.xlsx", [*GRID, [6, 8, "f"]])
    a = _xlsx(tmp_path / "a.xlsx", [*[r for r in _grid(B3=99) if r[0] != 5], [6, 8, "f"]])
    _edit(b, {"xl/worksheets/sheet1.xml": ("</row></sheetData>", '<c r="D7"><f>A6+1</f><v>6</v></c></row></sheetData>')})
    _spark(b, "xl/worksheets/sheet1.xml", [("Data!A2:B7", "F2")])
    (kind, risks), _w = _merge2(a, b, lambda r, c, m, rm: c < 3)
    assert kind == "ask"
    assert (len(risks), len(risks.unmoved), len(risks.lost)) == (1, 1, 1)
    text = save_guard.ref_breaks_text(risks)
    assert [k in text for k in ("#REF!", "스파크라인 1개", "배열 수식의 결과 셀 1개")] == [True] * 3


ARR = [(1, 1, 4, 1)]


@pytest.mark.parametrize("cells, want", [
    ([(2, 1)], ([(2, 1)], 0, 0)),
    ([(1, 1)], ([], 1, 3)),
    ([(1, 1), (3, 1)], ([], 1, 2)),
    ([(1, 1), (2, 1), (3, 1), (4, 1)], ([], 0, 0)),
    ([(5, 1), (2, 2)], ([], 0, 0)),
])
def test_array_effects(cells, want):
    rows = [["same", "x", "y"]] * 3
    m = [[("changed", "x", "y") for _ in rows] for _ in range(7)]
    rm = [(r, r) for r in range(7)]
    eff = mn.array_effects(m, rm, None, dict.fromkeys(cells, DIR_A2B), mn.layout2(DIR_A2B), ARR)
    assert (list(eff.lost), eff.heads, eff.rest) == want
    assert not mn.array_effects(m, rm, None, dict.fromkeys(cells, DIR_B2A), mn.layout2(DIR_A2B), ARR).lost


def test_array_effects_when_the_formula_row_is_removed():
    """첫 칸의 행이 지워지면 수식도 없어져 나머지 칸은 값으로 남는다."""
    m = [[("same", "x", "x")] * 3 for _ in range(7)]
    m[1] = [("only_b", "", "y")] * 3
    m[3] = [("changed", "x", "y")] * 3
    rm = [(r, r) if r != 1 else (None, 1) for r in range(7)]
    d = {**{(1, c): DIR_A2B for c in range(3)}, (3, 1): DIR_A2B}
    eff = mn.array_effects(m, rm, None, d, mn.layout2(DIR_A2B), ARR)
    assert (list(eff.lost), eff.heads, eff.rest) == ([], 1, 2)


def test_array_range_shrinks_when_its_last_row_is_removed(tmp_path):
    """범위의 끝이 그대로면 바로 아래 행까지 배열에 들어가, Excel 이 그 칸의 값을 계산 결과로 바꾼다."""
    p = _array(tmp_path / "g.xlsx", GRID)
    _write_patches_to_file(p, {}, delete_row_nums={5}, sheet_name="Data")
    assert 'ref="B2:B4"' in _part(p, "xl/worksheets/sheet1.xml").decode()
    p = _array(tmp_path / "one.xlsx", GRID)
    _write_patches_to_file(p, {}, delete_row_nums={3, 4, 5}, sheet_name="Data")
    assert 'ref="B2"' in _part(p, "xl/worksheets/sheet1.xml").decode()       # 한 칸만 남은 범위
    p = _array(tmp_path / "h.xlsx", GRID)
    _write_patches_to_file(p, {}, delete_row_nums={3}, sheet_name="Data")
    assert 'ref="B2:B4"' in _part(p, "xl/worksheets/sheet1.xml").decode()


# ── 4) 3파일 저장 ────────────────────────────────────────────────────────────

def _merge3(tmp_path, base, left, decide, **kw):
    """왼쪽만 고친 3파일 병합을 저장한다 — decide(r, c, 셀, 행 정보) 인 칸."""
    trio = [_rows(p) for p in (left, base, base)]
    cm = match_columns3(*trio, 0)
    m, rm = compute_diff3(*trio, 0, 0, cm)
    d = {(r, c): SRC_LEFT for r, row in enumerate(m) for c, x in enumerate(row)
         if x[1] != x[2] and decide(r, c, x, rm[r])}
    out, info = str(tmp_path / "out.xlsx"), {}
    n = write_merge3(base, out, [("Data", m, rm, cm, d)], {SRC_LEFT: left, SRC_RIGHT: base}, info=info, **kw)
    return n, out, info


def test_three_way_collects_everything_in_one_question(tmp_path):
    base = _with_chart(tmp_path / "b.xlsx", SALES, "=B4*2")
    left = _xlsx(tmp_path / "l.xlsx", [r for r in SALES if r[0] != "M3"])
    every = lambda r, c, x, rm: x[2] != "" and rm[0] is None
    with pytest.raises(RefBreaksError) as e:
        _merge3(tmp_path, base, left, every, allow_ref_breaks=False)
    risks = e.value.breaks
    assert isinstance(risks, SaveRisks) and len(risks) == 1 and len(risks.unmoved) == 1
    assert not os.path.exists(tmp_path / "out.xlsx")
    _n, out, info = _merge3(tmp_path, base, left, every)
    assert len(_rows(out)) == len(SALES) - 1 and len(info["unmoved"]) == 1


def test_three_way_counts_lost_array_values(tmp_path):
    base = _array(tmp_path / "b.xlsx", GRID)
    left = _xlsx(tmp_path / "l.xlsx", _grid(B3=99, B5=98))
    with pytest.raises(RefBreaksError) as e:
        _merge3(tmp_path, base, left, lambda *_: True, allow_ref_breaks=False)
    assert e.value.breaks.lost == ["Data!B3", "Data!B5"]
    _n, _out, info = _merge3(tmp_path, base, left, lambda *_: True)
    assert (info["counts"]["array_lost"], info["counts"]["array_rest"]) == (2, 0)
    assert "배열 수식의 결과 셀 2개" in diff3_view._side_effects_text(info["counts"])


# ── 5) 화면 ─────────────────────────────────────────────────────────────────

@pytest.fixture
def ask(monkeypatch):
    class Ask:
        yes, log = False, []

        def texts(self, title):
            return [t for k, t in self.log if k == title]
    a = Ask()
    a.log = []

    def question(_p, title, text, *_a, **_k):
        a.log.append((title, text))
        return QMessageBox.Yes if a.yes else QMessageBox.No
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


def _select(t, cells):
    sel = QItemSelection()
    for r, c in cells:
        sel.select(t.model().index(r, c), t.model().index(r, c))
    t.selectionModel().select(sel, QItemSelectionModel.ClearAndSelect)


def _open2(win, a, b):
    v = win.open_file_compare(a, b)
    assert _wait(lambda: v._diff_matrix and v.status.currentMessage().startswith("비교 완료"))
    return v


def test_two_way_status_names_the_array_cells(win, ask, tmp_path):
    a = _xlsx(tmp_path / "a.xlsx", _grid(B2=1, B3=99))
    b = _array(tmp_path / "b.xlsx", GRID)
    v = _open2(win, a, b)
    _select(v.panel_a.table, [(2, 1)])
    v._stage_selected(DIR_A2B)
    assert "Excel에서 다시 계산됨: 배열 수식의 결과 셀 1개" in v.status.currentMessage()
    before = open(b, "rb").read()
    v._save_staged("b")
    assert _wait(lambda: ask.texts("저장 전 확인"))
    assert _wait(lambda: not v._saving_now())
    assert len(ask.log) == 1 and open(b, "rb").read() == before
    assert v.status.currentMessage() == "저장이 취소되었습니다. 배열 수식의 결과 셀이 포함되어 있습니다."
    _select(v.panel_a.table, [(1, 1)])                         # 첫 칸까지 함께 바꾸면 값이 남는다
    v._stage_selected(DIR_A2B)
    msg = v.status.currentMessage()
    assert "다시 계산됨" not in msg and "값으로 대체: 배열 수식의 나머지 셀 2개" in msg


def test_three_way_note_still_counts_array_cells_after_a_save(win, ask, tmp_path):
    ask.yes = True
    base = _array(tmp_path / "base.xlsx", GRID)
    left = _xlsx(tmp_path / "left.xlsx", _grid(B3=99, B4=98))
    v = win.open_merge3(left, base, _array(tmp_path / "right.xlsx", GRID), str(tmp_path / "res.xlsx"))
    assert _wait(lambda: v._compared and not v._computing)
    v._clear_decisions()
    for row in (2, 3):
        _select(v.panel_b.table, [(row, 1)])
        v._stage_selected("l>b")
        assert "배열 수식의 결과 셀" in v.status.currentMessage(), row
        v._save()
        assert _wait(lambda: not v._saving_now() and len(ask.texts("저장 완료")) == row - 1)


FEES = [["Room", "Rate", "Fee"], [101, 5, 50], [102, 6, 60], [103, 7, 70]]


def _fees(path, formulas=(), **changes):
    rows = [list(r) for r in FEES]
    for at, v in changes.items():
        rows[int(at[1:]) - 1][ord(at[0]) - 65] = v
    p = _xlsx(path, rows)
    for ref in formulas:
        cell = re.search(rf'<c r="{ref}"[^>]*>', _part(p, "xl/worksheets/sheet1.xml").decode()).group(0)
        _edit(p, {"xl/worksheets/sheet1.xml": (cell, f"{cell}<f>B{ref[1:]}*10</f>")})
    return p


@pytest.fixture
def slow(monkeypatch):
    """수식 위치 읽기를 시험이 풀어 줄 때까지 붙든다."""
    import threading
    gate = threading.Event()
    from excelmerge import diff3_workers
    real = diff3_workers.load_formula_flags_any
    monkeypatch.setattr(diff3_workers, "load_formula_flags_any", lambda *a: (gate.wait(20), real(*a))[1])
    yield gate
    gate.set()


def _trio(tmp_path, left, right=None):
    base = _fees(tmp_path / "base.xlsx", ("C2", "C3", "C4"))
    return (_fees(tmp_path / "left.xlsx", **left), base, _fees(tmp_path / "right.xlsx", ("C2", "C3", "C4"),
                                                               **(right or {})))


def test_automatic_merge_note_gets_the_formula_count(win, ask, tmp_path, slow):
    res = str(tmp_path / "res.xlsx")
    v = win.open_merge3(*_trio(tmp_path, {"C2": 51, "C3": 61}), res)
    assert _wait(lambda: "자동 병합 준비됨" in v.status.currentMessage())
    assert "값으로 대체" not in v.status.currentMessage()        # 아직 모르는 수는 적지 않는다
    slow.set()
    assert _wait(lambda: "값으로 대체: 수식 2개" in v.status.currentMessage())
    assert v.status.currentMessage().startswith("비교 완료")


def test_first_manual_preparation_gets_the_formula_count(win, ask, tmp_path, slow):
    v = win.open_merge3(*_trio(tmp_path, {"C2": 51, "C3": 61}), str(tmp_path / "res.xlsx"))
    assert _wait(lambda: not v._computing and v._matrix)
    v._clear_decisions()
    _select(v.panel_b.table, [(1, 2)])
    v._stage_selected("l>b")
    assert "병합 준비: 셀 1개" in v.status.currentMessage()
    slow.set()
    assert _wait(lambda: "값으로 대체: 수식 1개" in v.status.currentMessage())
    assert "병합 준비: 셀 1개" in v.status.currentMessage()


def test_a_newer_message_is_not_replaced(win, ask, tmp_path, slow):
    v = win.open_merge3(*_trio(tmp_path, {"C2": 51}), str(tmp_path / "res.xlsx"))
    assert _wait(lambda: "자동 병합 준비됨" in v.status.currentMessage())
    v.status.showMessage("다른 안내")
    slow.set()
    assert _wait(lambda: v._formulas.get(v._current_sheet))
    assert v.status.currentMessage() == "다른 안내"


def test_saving_early_still_asks_with_the_right_count(win, ask, tmp_path, slow):
    """수식 위치를 읽는 중에 저장해도 화면은 멈추지 않고, 읽힌 뒤 맞는 수로 묻는다."""
    res = str(tmp_path / "res.xlsx")
    v = win.open_merge3(*_trio(tmp_path, {"C2": 51, "C3": 61, "B4": 8}, {"B4": 9}), res)      # B4 는 충돌
    assert _wait(lambda: "자동 병합 준비됨" in v.status.currentMessage())
    v._save()
    assert not ask.log and v._saving_now()
    assert v.status.currentMessage() == "저장할 내용을 확인하는 중..."
    slow.set()
    assert _wait(lambda: ask.log)
    assert [t for t, _x in ask.log] == ["포함되지 않는 변경 내용"]
    assert "수식 2개가 값으로 대체됩니다." in ask.log[0][1]
    assert not v._saving_now() and not os.path.exists(res)
    ask.yes = True
    v._save()
    assert _wait(lambda: not v._saving_now() and os.path.exists(res))
    assert _rows(res)[1][2] == "51"


def test_reopening_while_waiting_forgets_the_save(win, ask, tmp_path, slow):
    v = win.open_merge3(*_trio(tmp_path, {"C2": 51, "B4": 8}, {"B4": 9}), str(tmp_path / "res.xlsx"))
    assert _wait(lambda: "자동 병합 준비됨" in v.status.currentMessage())
    v._save()
    assert v._saving_now()
    v._start_session()
    slow.set()
    assert _wait(lambda: v._compared and "값으로 대체: 수식 1개" in v.status.currentMessage())
    assert not ask.log and not v._saving_now()


def test_formula_positions_that_cannot_be_read_do_not_block_the_save(win, ask, tmp_path, monkeypatch):
    from excelmerge import diff3_workers

    def broken(*_a):
        raise OSError("gone")
    monkeypatch.setattr(diff3_workers, "load_formula_flags_any", broken)
    v = win.open_merge3(*_trio(tmp_path, {"C2": 51, "B4": 8}, {"B4": 9}), str(tmp_path / "res.xlsx"))
    assert _wait(lambda: "자동 병합 준비됨" in v.status.currentMessage())
    v._save()
    assert _wait(lambda: ask.log)
    assert "값으로 대체" not in ask.log[0][1]


def test_formula_positions_in_a_long_sheet(tmp_path):
    """토막으로 나눠 읽어도 빠지는 칸이 없다."""
    p = _xlsx(tmp_path / "f.xlsx", [["x"]])
    body = "".join(f'<row r="{r}"><c r="A{r}"><v>{r}</v></c><c r="B{r}" s="1">' + (
        "<f>1</f>" if r % 7 == 0 else "") + f'<v>{"0" * 40}</v></c></row>' for r in range(1, 20001))
    _edit(p, add={"xl/worksheets/sheet1.xml": f"<worksheet><sheetData>{body}</sheetData></worksheet>"})
    assert loaders.load_formula_flags_any(p, "Data") == {(r - 1, 1) for r in range(7, 20001, 7)}


def test_formula_positions_of_several_shapes(tmp_path):
    body = ('<row r="2"><c r="A2"><v>1</v></c><c r="B2" s="3"><f>A2</f><v>1</v></c><c r="C2"/>'
            '<c r="D2" t="str"><f t="shared" si="0"/><v>x</v></c></row>'
            '<row r="3"><c r="A3" t="inlineStr"><is><t>&lt;f&gt;</t></is></c><c r="AB3"><f>1</f></c></row>')
    p = _edit(_xlsx(tmp_path / "f.xlsx", [["x"]]), add={"xl/worksheets/sheet1.xml": (
        '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<sheetData>{body}</sheetData></worksheet>')})
    assert loaders.load_formula_flags_any(p, "Data") == {(1, 1), (1, 3), (2, 27)}
