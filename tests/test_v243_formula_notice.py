# -*- coding: utf-8 -*-
"""'수식 포함' 저장(v243) — Excel 이 다시 계산하면 결과가 달라지는 수식을 빠짐없이 알리나, 파일이 깨지지 않나.

기대값은 모두 Excel 로 다시 계산해 확인한 것이다. 여기서는 계산기가 없는 함수가 많아 알림만 본다."""
import io
import re
import zipfile

import pytest

import formula_sim as sim
from excelmerge import cell_scan, merge_notes, ooxml
from excelmerge.constants import ErrorText
from excelmerge.formula_merge import World
from formula_sim import merge, write_book

REF = [["Key", "Cost", "Area"], *[[f"K{i}", i * 5, i] for i in range(1, 9)]]


def _with(at, value, rows=REF):
    rows = [list(r) for r in rows]
    rows[at[0] - 1][at[1] - 1] = value
    return rows


def _paths(tmp_path):
    return [str(tmp_path / f"{n}.xlsx") for n in ("a", "b", "out")]


def _one(tmp_path, formula, ref_a, ref_b=REF, *, key="K3", names=(), names_b=None, edit=None, edit_b=None, **kw):
    """A 의 S!C2 에만 수식이 있고 Ref 시트는 병합하지 않는다 → 저장 결과."""
    a, b, out = _paths(tmp_path)
    head = ["ID", "찾는 값", "결과"]
    write_book(a, {"S": [head, [1, key, "=" + formula]], "Ref": ref_a}, names=names, edit=edit,
               shown={"S": [head, ["1", str(key), "7"]]})
    write_book(b, {"S": [head, [1, key, 0]], "Ref": ref_b}, names=names if names_b is None else names_b, edit=edit_b)
    return merge(a, b, out, **kw)


def _told(got) -> bool:
    assert got.result.kept == 1 and not got.result.values, got.reasons()
    return bool(got.result.differs)


# ── 조회 — '달라진 행에 찾는 값이 없으면 결과는 그대로' 를 쓸 수 없는 모양 ─────────────

WIDE = [["", "Jan", "Feb", "Mar"], ["Cost", 10, 20, 30]]


@pytest.mark.parametrize("formula, ref_a, ref_b, key", [
    ('HLOOKUP("Feb",Ref!A1:D2,2,FALSE)', _with((2, 3), 99, WIDE), WIDE, "K3"),
    ('INDEX(Ref!A2:D2,MATCH("Feb",Ref!A1:D1,0))', _with((2, 3), 99, WIDE), WIDE, "K3"),
    ('SUMIF(Ref!A1:D1,"Feb",Ref!A2:D2)', _with((2, 3), 99, WIDE), WIDE, "K3"),
    ('_xlfn.XLOOKUP(16,Ref!B2:B9,Ref!C2:C9,0,-1)', _with((4, 3), 99), REF, "K3"),
    ('COUNTIF(Ref!B2:B9,B2)', _with((3, 2), 99), REF, ">20"),
    ('VLOOKUP(LEFT(B2,2),Ref!A2:C9,2,FALSE)', _with((4, 2), 99), REF, "K3-1"),
    ('INDEX(Ref!B2:B9,MATCH(B2,Ref!A2:A9,0)+1)', _with((5, 2), 99), REF, "K3"),
    ('INDEX(Ref!B2:B9,C1)', _with((5, 2), 99), REF, "K3"),
    ('INDIRECT("Ref!B"&ROW())', _with((2, 2), 99), REF, "K3"),
    ('SUM(OFFSET(Ref!A1,1,1,3,1))', _with((3, 2), 99), REF, "K3"),
    ('CELL("contents",Ref!B3)', _with((3, 2), 99), REF, "K3"),
])
def test_a_lookup_that_reads_other_rows_is_reported(tmp_path, formula, ref_a, ref_b, key, qapp):
    assert _told(_one(tmp_path, formula, ref_a, ref_b, key=key))


@pytest.mark.parametrize("formula", [
    "VLOOKUP(B2,Ref!A2:C9,2,FALSE)", "INDEX(Ref!B2:B9,MATCH(B2,Ref!A2:A9,0))", "SUMIF(Ref!A2:A9,B2,Ref!B2:B9)",
    "SUMIF(Ref!A2:A9,B2,Ref!B2)", "SUBTOTAL(9,Ref!C2:C9)", "MATCH(B2,Ref!A2:A9,0)"])
def test_a_change_the_formula_does_not_read_is_not_reported(tmp_path, formula, qapp):
    assert not _told(_one(tmp_path, formula, _with((7, 2), 99)))


# ── 보이는 것은 같아도 다른 것 ───────────────────────────────────────────────

def _as_text(ref, value):
    return lambda name, xml: xml.replace(f'<c r="{ref}"><v>{value}</v></c>',
                                         f'<c r="{ref}" t="inlineStr"><is><t>{value}</t></is></c>') if name == "Ref" else xml


@pytest.mark.parametrize("formula", ["SUM(Ref!B2:B9)", "Ref!B4*2", 'COUNTIF(Ref!B2:B9,"15")', "SUM(COSTS)"])
def test_a_number_stored_as_text_is_not_the_same_value(tmp_path, formula, qapp):
    names = [("COSTS", "Ref!$B$2:$B$9")]
    assert _told(_one(tmp_path, formula, REF, names=names, edit_b=_as_text("B4", 15)))
    both = _as_text("B4", 15)
    assert not _told(_one(tmp_path, formula, REF, names=names, edit=both, edit_b=both))


def _hide(*rows):
    return lambda name, xml: re.sub(r'<row r="(%s)">' % "|".join(map(str, rows)), r'<row r="\1" hidden="1">', xml) if name == "Ref" else xml


def test_rows_hidden_in_only_one_file_change_a_subtotal(tmp_path, qapp):
    formula = "SUBTOTAL(9,Ref!B2:B9)"
    assert _told(_one(tmp_path, formula, REF, edit=_hide(3, 4)))
    assert _told(_one(tmp_path, formula, REF, edit_b=_hide(3)))
    assert not _told(_one(tmp_path, formula, REF, edit=_hide(3, 4), edit_b=_hide(3, 4)))
    assert not _told(_one(tmp_path, "SUBTOTAL(9,Ref!B5:B9)", REF, edit=_hide(3, 4)))
    assert not _told(_one(tmp_path, "SUM(Ref!B2:B9)", REF, edit=_hide(3, 4)))


def test_hidden_rows_are_read_in_any_attribute_order():
    xml = (b'<sheetData><row hidden="1" r="2"/><row r="3" spans="1:2" hidden="true"><c r="A3"/></row><row r="4" hidden="0"/>'
           b"<x:row r='6' x:z='1' hidden='1'/></sheetData><cols><col hidden=\"1\"/></cols>")
    assert cell_scan.hidden_rows(xml) == [1, 2, 5]


# ── 이름 정의 — 가리키는 것을 끝까지 따라간다 ─────────────────────────────────────

@pytest.mark.parametrize("names, formula", [
    ([("COSTS", "Ref!$B$2:$B$9"), ("ALL", "SUM(COSTS)")], "ALL*2"),
    ([("DYN", "OFFSET(Ref!$A$1,1,1,COUNTA(Ref!$A:$A)-1,1)")], "SUM(DYN)"),
    ([("ROWCOST", "Ref!$B1")], "ROWCOST*2"),
    ([("ONE", "TWO"), ("TWO", "ONE+Ref!$B$3")], "ONE"),      # 서로를 가리켜도 맴돌지 않는다
])
def test_a_name_is_followed_to_the_cells(tmp_path, names, formula, qapp):
    assert _told(_one(tmp_path, formula, _with((3, 2), 99), names=names))
    assert not _told(_one(tmp_path, formula, REF, names=names))


def test_a_function_defined_as_a_name_is_compared(tmp_path, qapp):
    mine, other = ([("두배", f"_xlfn.LAMBDA(_xlpm.x,_xlpm.x*{n})")] for n in (2, 3))
    assert _told(_one(tmp_path, "두배(A2)", REF, names=mine, names_b=other))
    assert not _told(_one(tmp_path, "두배(A2)", REF, names=mine))


# ── 표 ───────────────────────────────────────────────────────────────────────

def _table(path, *, totals=False, last=9):
    """Ref 시트의 A1:C9 를 표 T1 로 만든다. totals = 마지막 행이 요약 행이다."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    main, office = "http://schemas.openxmlformats.org/spreadsheetml/2006/main", "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    sheet = "xl/worksheets/sheet2.xml"
    parts[sheet] = parts[sheet].replace(b"</worksheet>", b'<tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>')
    parts["xl/worksheets/_rels/sheet2.xml.rels"] = (
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" '
        f'Type="{office}/table" Target="../tables/table1.xml"/></Relationships>').encode()
    parts["xl/tables/table1.xml"] = (
        f'<table xmlns="{main}" id="1" name="T1" displayName="T1" ref="A1:C{last}"{" totalsRowCount='1'" if totals else ""}>'
        '<tableColumns count="3"><tableColumn id="1" name="Key"/><tableColumn id="2" name="Cost"/><tableColumn id="3" name="Area"/>'
        "</tableColumns></table>").encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in parts.items():
            z.writestr(n, data)


def _with_table(tmp_path, formula, ref_a, ref_b=REF, *, totals=(False, False)):
    a, b, out = _paths(tmp_path)
    head = ["ID", "찾는 값", "결과"]
    write_book(a, {"S": [head, [1, "K3", "=" + formula]], "Ref": ref_a}, shown={"S": [head, ["1", "K3", "7"]]})
    write_book(b, {"S": [head, [1, "K3", 0]], "Ref": ref_b})
    for path, total in zip((a, b), totals):
        _table(path, totals=total)
    return merge(a, b, out)


def test_a_table_column_is_compared(tmp_path, qapp):
    swapped = [REF[0], REF[2], REF[1], *REF[3:]]
    assert not _told(_with_table(tmp_path, "SUM(T1[Cost])", REF))
    assert not _told(_with_table(tmp_path, "SUM(T1[Cost])", _with((3, 3), 99)))     # 다른 열
    assert _told(_with_table(tmp_path, "SUM(T1[Cost])", _with((3, 2), 99)))
    assert not _told(_with_table(tmp_path, "SUM(T1[Cost])", swapped))               # 순서만 다르다
    assert _told(_with_table(tmp_path, "INDEX(T1[Cost],1)", swapped))


def test_a_total_row_the_target_does_not_have_is_refused(tmp_path, qapp):
    formula = "T1[[#Totals],[Cost]]"
    assert _with_table(tmp_path, formula, REF, totals=(True, True)).formulas()["C2"] == "=" + formula
    got = _with_table(tmp_path, formula, REF, totals=(True, False))
    assert got.reasons() == {"C2": "table"} and "C2" not in got.formulas()


# ── 자리 ─────────────────────────────────────────────────────────────────────

H = ["ID", "품목", "값", "식"]


def _rows(formula, *order):
    return [H, *[[i, f"P{i}", i * 10, 0] for i in order], ["합계", "", "", formula]]


def _pair(tmp_path, a, b, **kw):
    paths = _paths(tmp_path)
    show = lambda raw: {"S": [[str(v) if not sim.is_formula(v) else "7" for v in row] for row in raw]}
    write_book(paths[0], {"S": a}, shown=show(a))
    write_book(paths[1], {"S": b}, shown=show(b))
    return merge(*paths, **kw)


def test_the_result_of_match_is_a_position(tmp_path, qapp):
    """A 의 새 행은 시트 끝에 붙는다 — 찾는 값은 있어도 몇 번째인지가 달라진다."""
    a = _rows('MATCH("P3",B:B,0)', 1, 2, 3)
    a[-1][-1] = '=MATCH("P3",B:B,0)'
    b = _rows(0, 1, 3)
    got = _pair(tmp_path, a, b)
    assert "D4" in {n.cell for n in got.result.differs} and got.formulas()["D4"] == '=MATCH("P3",B:B,0)'


def test_a_sum_range_given_by_its_first_cell_must_stay_in_place(tmp_path, qapp):
    """SUMIF(찾는 범위, 조건, 첫 칸) — 첫 칸만 따라가면 더하는 칸들이 엉뚱해진다."""
    a, b = _rows(0, 1, 2, 3), _rows(0, 3, 2, 1)
    a[-1][-1] = '=SUMIF(B2:B4,"P1",C2)'
    got = _pair(tmp_path, a, b, cells={(4, 3)})
    assert got.reasons() == {"D5": "range"}
    a[-1][-1] = '=SUMIF(B2:B4,"P1",C2:C4)'
    assert _pair(tmp_path, a, b, cells={(4, 3)}).formulas()["D5"] == '=SUMIF(B2:B4,"P1",C2:C4)'


def test_an_array_formula_that_stays_does_not_see_the_added_rows(tmp_path, qapp):
    """배열 수식은 그대로 두고 병합한다. 같은 수식이라도 새 행이 그 범위 밖에 붙으면 결과가 다르다."""
    rows = lambda *ids: [["ID", "P", "Q", "식"], *[[i, i * 10, 2, 0] for i in ids]]
    a, b, out = _paths(tmp_path)
    total = lambda rows, last: [rows[0], ["합계", "", "", f"=SUMPRODUCT(B3:B{last},C3:C{last})"], *rows[1:]]
    array = lambda _n, xml: re.sub(r'(<c r="D2"[^>]*>)<f>', r'\1<f t="array" ref="D2">', xml)
    write_book(a, {"S": total(rows(1, 2, 3), 5)}, edit=array)
    write_book(b, {"S": total(rows(1, 2), 4)}, edit=array)
    got = merge(a, b, out)
    assert got.formulas()["D2"].endswith("SUMPRODUCT(B3:B4,C3:C4)")      # 앞에 배열 수식 표시가 붙는다
    assert "D2" in {x.cell for x in (*got.result.differs, *got.result.skipped)}


def test_every_step_of_a_running_balance_is_reported(tmp_path, qapp):
    """잔액 = 윗줄 + 이번 줄. 위쪽 값 하나를 병합하지 않으면 그 아래가 모두 달라진다(8단계에서 끊겼다)."""
    n = 60
    a = [["ID", "V", "잔액"], *[[i, i + (i == 2), f"=C{i}+B{i + 1}" if i > 1 else "=B2"] for i in range(1, n + 1)]]
    b = [["ID", "V", "잔액"], *[[i, i, 0] for i in range(1, n + 1)]]
    paths = _paths(tmp_path)
    write_book(paths[0], {"S": a})
    write_book(paths[1], {"S": b})
    got = merge(*paths, cols={2})
    assert {x.cell for x in got.result.differs} == {f"C{r}" for r in range(3, n + 2)}


# ── 저장한 파일 ──────────────────────────────────────────────────────────────

@pytest.mark.parametrize("newline", ["\r\n", "\n", "\r"])
def test_a_formula_with_line_breaks_keeps_the_file_readable(tmp_path, newline, qapp):
    """Excel 은 셀 안에서 줄을 바꾼 수식을 CR LF 로 적는다. 그대로 옮기면 &#13; 이 되어 Excel 이 파일을 열지 못한다."""
    a, b, out = _paths(tmp_path)
    rows = lambda f: {"S": [["ID", "V", "식"], [1, 5, f]]}
    write_book(a, rows("=B2*\n2"), shown={"S": [["ID", "V", "식"], ["1", "5", "10"]]})
    with zipfile.ZipFile(a) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    with zipfile.ZipFile(a, "w") as z:
        for n, data in parts.items():
            z.writestr(n, data.replace(b"B2*\n2", b"B2*" + newline.encode() + b"2"))
    write_book(b, rows(0))
    got = merge(a, b, out)
    with zipfile.ZipFile(out) as z:
        xml = z.read("xl/worksheets/sheet1.xml")
    assert b"&#13;" not in xml and b"\r" not in xml.split(b"<sheetData")[1] and got.formulas()["C2"] == "=B2*\n2"


def test_a_value_that_replaces_a_number_with_nothing_or_an_error_is_counted(tmp_path, qapp):
    a, b, out = _paths(tmp_path)
    head = ["ID", "V", "식"]
    write_book(a, {"S": [head, [1, 5, "=없는함수(B2)"], [2, 6, "=없는함수(B3)"], [3, 7, "=없는함수(B4)"]]},
               shown={"S": [head, ["1", "5", ""], ["2", "6", "#DIV/0!"], ["3", "7", "8"]]})
    write_book(b, {"S": [head, [1, 5, 50], [2, 6, 60], [3, 7, 70]]})
    got = merge(a, b, out)
    assert (got.result.blanks, got.result.errors, len(got.result.values)) == (1, 1, 3)
    assert isinstance(sim.values(out, "S")[2][2], ErrorText)
    assert ("값으로 저장된 수식: 셀 3개 (사용자 정의 함수 3개) · 빈 셀로 대체: 셀 1개 · 오류 값으로 대체: 셀 1개"
            in merge_notes.formula_result_text(got.result))


# ── 행 삭제와 #REF! 질문 ──────────────────────────────────────────────────────

def test_the_question_about_broken_references_looks_at_the_right_cells(tmp_path, qapp):
    """지우기 전 좌표와 저장한 뒤 좌표를 섞으면, 멀쩡한 저장을 막거나 정말로 깨지는 수식을 놓친다."""
    a, b, out = _paths(tmp_path)
    balance = lambda ids: {"S": [["ID", "V", "잔액"], *[[i, i, f"=N(C{r - 1})+B{r}" if r > 2 else "=B2"]
                                                       for r, i in enumerate(ids, 2)]]}
    show = lambda ids: {"S": [["ID", "V", "잔액"], *[[str(i), str(i), str(sum(ids[:n]))] for n, i in enumerate(ids, 1)]]}
    write_book(a, balance([1, 3, 4]), shown=show([1, 3, 4]))
    write_book(b, balance([1, 2, 3, 4]), shown=show([1, 2, 3, 4]))
    got = merge(a, b, out, allow=False)
    assert not got.worker.asked and got.formulas() == {"C2": "=B2", "C3": "=N(C2)+B3", "C4": "=N(C3)+B4"}
    # 병합하지 않은 C4 가 지운 3행을 가리킨다. 저장하면 C3 이 되고, 그 좌표는 이번에 쓴 수식의 지우기 전 좌표와 겹친다
    write_book(a, {"S": [["ID", "V", "식"], [1, 5, "=B2*2"], [4, 6, 1]]})
    write_book(b, {"S": [["ID", "V", "식"], [1, 5, 0], [2, 9, 0], [4, 6, "=B3+1"]]})
    got = merge(a, b, out, allow=False, cells={(1, 2), *((2, c) for c in range(3))})
    assert [(x["sheet"], x["cell"]) for x in got.worker.asked[0]] == [("S", "C4")]


# ── 다른 통합 문서 ────────────────────────────────────────────────────────────

def test_a_zip_that_is_not_a_workbook_has_nothing_to_point_at(tmp_path):
    """.xls 안의 테마와 .xlsb 도 ZIP 으로 열린다 — 3파일 비교에서 한 파일만 그런 형식일 수 있다."""
    path = tmp_path / "a.xls"
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("[Content_Types].xml", "<Types/>")
    world = World(str(path))
    assert not world.sheets and not world.has_name("X", None)


def test_values_kept_from_a_linked_workbook():
    main, rel = "http://schemas.openxmlformats.org/spreadsheetml/2006/main", "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    book = io.BytesIO()
    with zipfile.ZipFile(book, "w") as z:
        z.writestr("xl/workbook.xml", f'<workbook xmlns="{main}" xmlns:r="{rel}"><externalReferences><externalReference r:id="rId7"/>'
                                      "</externalReferences></workbook>")
        z.writestr("xl/_rels/workbook.xml.rels", '<Relationships><Relationship Id="rId7" Target="externalLinks/externalLink1.xml"/></Relationships>')
        z.writestr("xl/externalLinks/externalLink1.xml",
                   f'<externalLink xmlns="{main}"><externalBook><sheetNames><sheetName val="List"/><sheetName val="Other"/></sheetNames>'
                   '<sheetDataSet><sheetData sheetId="0"><row r="2"><cell r="B2"><v>100</v></cell><cell r="C2" t="str"><v>x</v></cell></row></sheetData>'
                   '<sheetData sheetId="1" refreshError="1"/></sheetDataSet></externalBook></externalLink>')
    with zipfile.ZipFile(book) as z:
        assert ooxml.linked_values(z, 1) == {"list": {(2, 2): ("n", "100"), (2, 3): ("str", "x")}, "other": {}}
        assert ooxml.linked_values(z, 2) == {} and ooxml.linked_books(z) == ("",)
