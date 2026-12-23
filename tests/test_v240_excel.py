# -*- coding: utf-8 -*-
"""v240 — 저장한 파일을 실제 Excel 로 열어 찾은 결함. 합성 데이터만 쓴다.

· Excel 이 파일을 열지 못한다: 한 칸 32,767자 초과, 1,048,576행 초과, 데이터 행이 모두 삭제된 표가 바로 아래의
  병합 칸 · 배열 수식을 담는 저장, 글자 '_x0041_' 이 든 머리글.
· 열리지만 값이 다르다: 새 오류(vm)가 남은 칸, 배열 수식 자리에 붙은 새 행, 병합 칸에 가린 새 행,
  행 삭제 뒤의 데이터 표 입력 셀 · 표에 저장된 수식.
"""
import re

import openpyxl
import pytest
from lxml import etree

from excelmerge import cell_scan, folder_compare, loaders, row_shift
from excelmerge.xlsx_writer import RefBreaksError, _write_patches_to_file
from tests.test_v240_book import NS, _array, _edit, _merge2, _merge3, _part, _rows, _table, _xlsx, fresh  # noqa: F401

SHEET = "xl/worksheets/sheet1.xml"
TABLE = "xl/tables/table1.xml"
ROWS = [["Code", "Name", "Qty"]] + [[f"K{i}", f"n{i}", i] for i in range(1, 6)]


def _save(src, tmp_path, patches=None, **kw):
    out = str(tmp_path / "out.xlsx")
    _write_patches_to_file(src, patches or {}, out_path=out, **kw)
    return out


def _new(*rows):
    return [[(c, v) for c, v in enumerate(r) if v] for r in rows]


# ── 1) 글자 ─────────────────────────────────────────────────────────────────

@pytest.mark.parametrize("text, stored", [
    ("a\x0bb", "a_x000B_b"),                    # 세로 탭 — Word 에서 붙여 넣은 줄바꿈
    ("_x0041_", "_x005F_x0041_"),
    ("_x000D_\n", "_x005F_x000D_\n"),
    ("_x0041\r\nb", "_x005F_x0041_x000D_\nb"),   # 뒤에 오는 _x000D_ 의 '_' 와 붙어도 _x0041_ 로 읽히지 않게
    ("a_x41_b", "a_x41_b"),                     # 그 꼴이 아니면 그대로
])
def test_text_is_escaped_like_excel(tmp_path, text, stored):
    src = _xlsx(tmp_path / "b.xlsx", ROWS)
    out = _save(src, tmp_path, {"B2": text}, insert_rows=_new(["K9", text]))
    root = etree.fromstring(_part(out, SHEET))
    got = {c.get("r"): c.findtext("m:is/m:t", namespaces=NS) for c in root.iter(f"{{{NS['m']}}}c")}
    assert got["B2"] == got["B7"] == stored
    assert _rows(out)[1][1] == _rows(out)[6][1] == text


# Excel 이 적는 수식 결과 — ="a"&CHAR(13)&CHAR(10)&"b" 와 ="_x0041_"
RESULTS = {"a_x000D_\nb": "a\r\nb", "_x005F_x0041_": "_x0041_", "x_x000B_y": "x\x0by"}


def _results_book(path):
    src = _xlsx(path, [["Code", "Name"]] + [[f"K{i}", "x"] for i in range(3)])
    for r, v in enumerate(RESULTS, 2):
        cell = re.search(rf'<c r="B{r}".*?</c>', _part(src, SHEET).decode()).group(0)
        _edit(src, {SHEET: (cell, f'<c r="B{r}" t="str"><f>_xlfn.CONCAT(D{r})</f><v>{v}</v></c>')})
    return src


@pytest.mark.parametrize("native", [True, False])
def test_control_characters_in_a_formula_result(tmp_path, native):
    a = _results_book(tmp_path / "a.xlsx")
    b = _xlsx(tmp_path / "b.xlsx", [["Code", "Name"]] + [[f"K{i}", "old"] for i in range(3)])

    def values(path):
        if native:
            return loaders.load_values_any(path, sheet_name="Data")
        with loaders.python_only_reads():
            return loaders.load_values_any(path, sheet_name="Data")
    assert [r[1] for r in values(a)[1:]] == list(RESULTS.values())
    assert _merge2(a, b)[0][0] == "done"                    # '_x000D_' 라는 글자가 저장되지 않는다
    root = etree.fromstring(_part(b, SHEET))
    got = {c.get("r"): c.findtext("m:is/m:t", namespaces=NS) for c in root.iter(f"{{{NS['m']}}}c")}
    assert [got[f"B{r}"] for r in (2, 3, 4)] == list(RESULTS)
    assert values(a) == values(b)
    assert folder_compare.content_equal(a, b)


@pytest.mark.parametrize("cell", [
    '<c t="str" r="B2"><v>a_x000D_b</v></c>',
    "<c r='B2' t='str'><f>1</f><v xml:space='preserve'>a_x000D_b</v></c>",
    '<c r="B2" t="str"><v><![CDATA[a_x000D_b]]></v></c>',
])
def test_escaped_results_are_found(cell):
    xml = f'<worksheet xmlns="{NS["m"]}"><sheetData><row r="2"><c r="A2" t="inlineStr"><is><t>_x000D_</t></is></c>' \
          f'{cell}<c r="C2" t="str"><f>_xlfn.X(1)</f><v>icon_x1</v></c></row></sheetData></worksheet>'
    assert cell_scan.escaped_results(xml.encode()) == [(1, 1, "a\rb")]
    if "CDATA" not in cell:
        xml = re.sub(r"<(/?)(?=\w)", r"<\1x:", xml.replace("xmlns=", "xmlns:x="))
        assert cell_scan.escaped_results(xml.encode()) == [(1, 1, "a\rb")]


def test_ids_read_the_same_in_every_kind_of_text_cell(tmp_path):
    """Excel 이 아닌 도구는 글자를 t="str" 로 적으면서 _xHHHH_ 를 이스케이프하지 않는다 — 보통 글자 칸과 똑같이 읽는다."""
    rows = [["Code", "Name"], ["K0", "item_x1234_y"], ["K1", "_xAC00_"]]
    a, b = _xlsx(tmp_path / "a.xlsx", rows), _xlsx(tmp_path / "b.xlsx", rows)
    for r in (2, 3):
        cell = re.search(rf'<c r="B{r}".*?</c>', _part(a, SHEET).decode()).group(0)
        _edit(a, {SHEET: (cell, f'<c r="B{r}" t="str"><v>{rows[r - 1][1]}</v></c>')})
    assert _rows(a) == _rows(b) == rows
    with loaders.python_only_reads():
        assert _rows(a) == rows


def test_scanning_results_does_not_search_the_sheet_again_for_every_cell():
    """없는 글자를 거꾸로 찾으면 칸마다 시트 처음까지 훑는다 — 4만 칸에 90초가 걸렸다."""
    class Sheet(bytes):
        def rfind(self, *a):
            at = super().rfind(*a)
            assert at >= 0, a[0]
            return at
    cells = "".join(f'<row r="{r}"><c r="A{r}" t="str"><v>a_x000D_{r}</v></c></row>' for r in range(1, 4))
    xml = Sheet(f'<worksheet xmlns="{NS["m"]}"><sheetData>{cells}</sheetData></worksheet>'.encode())
    assert cell_scan._scan_escaped(xml) == [(0, 0, "a\r1"), (1, 0, "a\r2"), (2, 0, "a\r3")]


def test_header_text_that_looks_escaped(tmp_path):
    def build(wb):
        wb["Data"].add_table(_table("Tab", "A1:C6", [("Code", {}), ("Name", {}), ("Qty", {})], totals=0))
        wb["Data"]["E2"] = "=SUM(Tab[Qty])"
    out = _save(_xlsx(tmp_path / "b.xlsx", ROWS, build), tmp_path, {"C1": "_x0041_"})
    assert b'name="_x005f_x0041_"' in _part(out, TABLE)
    assert b"Tab[_x005F_x0041_]" in _part(out, SHEET)      # 수식 글자도 같은 규칙 — 아니면 Excel 이 열지 못한다
    again = str(tmp_path / "again.xlsx")
    _write_patches_to_file(out, {"C1": "Count"}, out_path=again)
    assert b"Tab[Count]" in _part(again, SHEET)
    assert row_shift._xstring("_x0041\n") == "_x005f_x0041_x000a_"


@pytest.mark.parametrize("where", ["patch", "insert"])
def test_text_over_the_cell_limit_is_refused(tmp_path, where):
    src = _xlsx(tmp_path / "b.xlsx", ROWS)
    before = open(src, "rb").read()

    def save(text):
        kw = {"patches": {"B2": text}} if where == "patch" else {"insert_rows": _new(["K9", text])}
        return _save(src, tmp_path, **kw)
    assert len(_rows(save("x" * 32767))[1 if where == "patch" else 6][1]) == 32767
    for text in ("x" * 32768, "\U0001F600" * 16384):       # Excel 은 이모지를 두 글자로 센다
        with pytest.raises(ValueError, match="최대 글자 수"):
            save(text)
    assert open(src, "rb").read() == before


# ── 2) 새 행의 자리 ─────────────────────────────────────────────────────────

def test_rows_past_the_sheet_limit_are_refused(tmp_path):
    src = _xlsx(tmp_path / "b.xlsx", ROWS, lambda wb: wb["Data"].cell(1048576, 1, "end"))
    with pytest.raises(ValueError, match="최대 행 수"):
        _save(src, tmp_path, insert_rows=_new(["K9"]))


@pytest.mark.parametrize("merge, delete, row, want", [
    ("A6:A9", (), ["K9", "new"], 10),            # 마지막 행에서 아래로 병합 — 가려지지 않게 병합 다음부터
    ("A6:A9", (2, 3), ["K9", "new"], 8),         # 병합 칸도 함께 당겨진다
    ("A6:A9", (), [None, "new"], 7),             # 병합한 열에 쓰지 않으면 그대로
    ("A2:A5", (), ["K9", "new"], 7),
    ("A9:B10", (), ["K9", "new"], 7),
])
def test_new_rows_are_not_hidden_by_a_merged_cell(tmp_path, merge, delete, row, want):
    src = _xlsx(tmp_path / "b.xlsx", ROWS, lambda wb: wb["Data"].merge_cells(merge))
    out = _save(src, tmp_path, delete_row_nums=set(delete) or None, insert_rows=_new(row))
    ws = openpyxl.load_workbook(out)["Data"]
    assert ws.cell(want, 2).value == "new"
    if row[0]:
        assert ws.cell(want, 1).value == "K9"


@pytest.mark.parametrize("merge", ["A6:A1048576", "D1:E1048576"])
def test_a_column_merged_to_the_last_row_does_not_stop_a_save(tmp_path, merge):
    src = _edit(_xlsx(tmp_path / "b.xlsx", ROWS), {
        SHEET: ("</sheetData>", f'</sheetData><mergeCells count="1"><mergeCell ref="{merge}"/></mergeCells>')})
    out = _save(src, tmp_path, insert_rows=_new(["K9", "new", None, None, "memo"]))
    assert _rows(out)[6][1] == "new"


# 수식 범위 E2:E9 의 끝 결과는 빈 글자라 마지막 값은 6행이다
def _array_tail(path):
    return _array(path, [ROWS[0] + [None, "Calc"]] + [r + [None, r[2] * 2] for r in ROWS[1:]],
                  'IF(C2:C9>0,C2:C9*2,"")', "E2:E9", "E2")


def test_new_row_inside_an_array_formula_is_asked_about(tmp_path):
    b = _array_tail(tmp_path / "b.xlsx")
    a = _xlsx(tmp_path / "a.xlsx", _rows(b) + [["K9", "new", 9, None, "memo"]])
    before = open(b, "rb").read()
    (kind, risks), _w = _merge2(a, b)
    assert kind == "ask" and risks.lost == ["Data!E7"] and risks.must_ask()
    assert open(b, "rb").read() == before
    assert _merge2(a, b, allow_ref_breaks=True)[0][0] == "done"


def test_new_row_beside_an_array_formula_is_not_asked_about(tmp_path):
    b = _array_tail(tmp_path / "b.xlsx")
    a = _xlsx(tmp_path / "a.xlsx", _rows(b) + [["K9", "new", 9]])
    assert _merge2(a, b)[0][0] == "done"


def test_three_way_new_row_inside_an_array_formula(tmp_path):
    base = _array_tail(tmp_path / "b.xlsx")
    left = _xlsx(tmp_path / "l.xlsx", _rows(base) + [["K9", "new", 9, None, "memo"]])
    with pytest.raises(RefBreaksError) as e:
        _merge3(tmp_path, base, left, lambda *_: True, allow_ref_breaks=False)
    assert e.value.breaks.lost == ["Data!E7"]
    _n, _out, info = _merge3(tmp_path, base, left, lambda *_: True)
    assert info["counts"]["array_lost"] == 1


# ── 3) 남은 메타데이터 · 데이터 표 ──────────────────────────────────────────

def test_a_replaced_error_cell_drops_its_metadata(tmp_path):
    src = _edit(_xlsx(tmp_path / "b.xlsx", ROWS),
                {SHEET: ('<c r="C3" t="n"><v>2</v>', '<c r="C3" t="e" cm="1" vm="1"><v>#VALUE!</v>')})
    out = _save(src, tmp_path, {"C3": "77"})
    cell = re.search(rb'<c r="C3"[^>]*>', _part(out, SHEET)).group(0)
    assert b"vm=" not in cell and b"cm=" not in cell


def _data_table(path):
    def build(wb):
        ws = wb["Data"]
        ws["G12"], ws["G13"], ws["F4"], ws["G4"] = 3, 4, 1, 12
    src = _xlsx(path, ROWS, build)
    cell = re.search(r'<c r="G4"[^>]*>', _part(src, SHEET).decode()).group(0)
    return _edit(src, {SHEET: (cell, cell + '<f t="dataTable" ref="G4:I6" dt2D="1" dtr="1" r1="G12" r2="G13"/>')})


@pytest.mark.parametrize("delete, want", [
    ({2}, {"r1": "G11", "r2": "G12"}),
    ({5}, {"r1": "G11", "r2": "G12"}),
    ({12}, {"r1": "G12", "r2": "G12", "del1": "1"}),       # 입력 셀이 지워지면 Excel 처럼 표시만 한다
    ({12, 13}, {"r1": "G12", "r2": "G13", "del1": "1", "del2": "1"}),
])
def test_data_table_inputs_follow_removed_rows(tmp_path, delete, want):
    out = _save(_data_table(tmp_path / "b.xlsx"), tmp_path, delete_row_nums=delete)
    f = next(etree.fromstring(_part(out, SHEET)).iter(f"{{{NS['m']}}}f"))
    assert {k: f.get(k) for k in ("r1", "r2", "del1", "del2") if f.get(k)} == want


def test_the_formula_row_of_a_data_table_cannot_be_removed_alone(tmp_path):
    src = _data_table(tmp_path / "b.xlsx")
    with pytest.raises(row_shift.TableEditError, match="G4:I6.*3행"):
        _save(src, tmp_path, delete_row_nums={2, 3})
    out = _save(src, tmp_path, delete_row_nums={3, 4, 5, 6})        # 표 전체를 함께 지우면 그대로 저장한다
    assert b"dataTable" not in _part(out, SHEET)


# ── 4) 표 ───────────────────────────────────────────────────────────────────

def _calc_table(path, sheets=None):
    """계산 열과 요약 행의 수식이 표 밖의 칸을 참조하는 표."""
    def build(wb):
        ws = wb["Data"]
        ws["C7"] = "=SUM(C2:C6)+$H$8"
        ws["H8"] = 1
        ws.add_table(_table("Tab", "A1:C7", [("Code", {}), ("Name", {}), ("Qty", {"totalsRowFunction": "custom"})]))
    p = _xlsx(path, sheets or ROWS, build)
    xml = _part(p, TABLE).decode()
    old = re.search(r'<tableColumn [^>]*name="Qty"[^>]*/>', xml).group(0)
    return _edit(p, {TABLE: (old, old[:-2] + "><calculatedColumnFormula>$H$8+D2</calculatedColumnFormula>"
                             "<totalsRowFormula>SUM(C2:C6)+$H$8</totalsRowFormula></tableColumn>")})


@pytest.mark.parametrize("delete, calc, total", [
    ({3}, "$H$7+D2", "SUM(C2:C5)+$H$7"),
    ({2}, "$H$7+D2", "SUM(C2:C5)+$H$7"),         # 첫 데이터 행이 지워지면 남은 첫 행 기준
    ({8}, "#REF!+D2", "SUM(C2:C6)+#REF!"),
    ({20}, "$H$8+D2", "SUM(C2:C6)+$H$8"),
])
def test_formulas_kept_in_a_table_follow_removed_rows(tmp_path, delete, calc, total):
    out = _save(_calc_table(tmp_path / "b.xlsx"), tmp_path, delete_row_nums=delete)
    root = etree.fromstring(_part(out, TABLE))
    assert root.findtext(".//m:calculatedColumnFormula", namespaces=NS) == calc
    assert root.findtext(".//m:totalsRowFormula", namespaces=NS) == total


def test_formulas_kept_in_a_table_of_another_sheet(tmp_path):
    src = _calc_table(tmp_path / "b.xlsx", {"Data": ROWS, "Rate": [["r"]] + [[i] for i in range(9)]})
    _edit(src, {TABLE: ("$H$8+D2<", "Rate!$A$8+D2<")})
    out = _save(src, tmp_path, sheet_name="Rate", delete_row_nums={3})
    root = etree.fromstring(_part(out, TABLE))
    assert root.findtext(".//m:calculatedColumnFormula", namespaces=NS) == "Rate!$A$7+D2"
    assert root.findtext(".//m:totalsRowFormula", namespaces=NS) == "SUM(C2:C6)+$H$8"


def _plain_table(path, build=None):
    def make(wb):
        wb["Data"].add_table(_table("Tab", "A1:C6", [("Code", {}), ("Name", {}), ("Qty", {})], totals=0))
        if build:
            build(wb["Data"])
    return _xlsx(path, ROWS, make)


@pytest.mark.parametrize("kind", ["merge", "array"])
def test_an_emptied_table_does_not_take_in_what_it_cannot_hold(tmp_path, kind):
    def build(ws):
        ws["A7"] = 1
        if kind == "merge":
            ws.merge_cells("A7:B7")
    src = _plain_table(tmp_path / "b.xlsx", build)
    if kind == "array":
        cell = re.search(r'<c r="A7"[^>]*>', _part(src, SHEET).decode()).group(0)
        _edit(src, {SHEET: (cell, cell + '<f t="array" ref="A7:A8">H1:H2*2</f>')})
    with pytest.raises(row_shift.TableEditError, match="모두 삭제되어"):
        _save(src, tmp_path, delete_row_nums={2, 3, 4, 5, 6})
    out = _save(src, tmp_path, delete_row_nums={2, 3, 4, 5})
    assert etree.fromstring(_part(out, TABLE)).get("ref") == "A1:C2"


def test_an_emptied_table_with_free_cells_below_is_saved(tmp_path):
    out = _save(_plain_table(tmp_path / "b.xlsx", lambda ws: ws.merge_cells("E7:F7")), tmp_path,
                delete_row_nums={2, 3, 4, 5, 6})
    assert etree.fromstring(_part(out, TABLE)).get("ref") == "A1:C2"


def test_a_merged_title_above_does_not_stop_a_table_from_growing(tmp_path):
    def build(wb):
        ws = wb["Data"]
        ws.insert_rows(1)
        ws["A1"] = "Title"
        ws.merge_cells("A1:C1")
        ws.add_table(_table("Tab", "A2:C7", [("Code", {}), ("Name", {}), ("Qty", {})], totals=0))
    out = _save(_xlsx(tmp_path / "b.xlsx", ROWS, build), tmp_path, insert_rows=_new(["K9", "new", "9"]))
    assert etree.fromstring(_part(out, TABLE)).get("ref") == "A2:C8"
