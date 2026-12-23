# -*- coding: utf-8 -*-
"""v238 2차 수정(저장) — 표 · 자동 필터 범위, 저장 검증의 새 행 자리, 기본 서식, #CALC! 칸이 있는 파일.

기대값은 저장본을 숨은 Excel 로 열어 정했다(표가 어긋나면 Excel 은 복구도 없이 열기를 거부한다). 합성 데이터만
쓴다. 저장 결과는 네이티브 모드(strict · 1 · 0)와 무관해야 하므로 모든 시험을 세 모드로 돈다.
"""
import hashlib
import re
import zipfile

import openpyxl
import pytest

from excelmerge import row_shift as rs
from excelmerge import xlsx_writer as xw
from excelmerge.loaders import clear_values_cache, load_values_any

from native_s1_support import need_native
from test_v238_writer import _R, NS, _attrs, _book, _names, _part

T = "xl/tables/table1.xml"
NEW = [[(0, "2001"), (1, "새1"), (2, "100")], [(0, "2002"), (1, "새2"), (2, "200")]]


@pytest.fixture(autouse=True, params=["strict", "1", "0"])
def mode(request, monkeypatch):
    if request.param != "0":
        need_native()
    monkeypatch.setenv("EXCELMERGE_NATIVE", request.param)
    clear_values_cache()


def _s(ref, text):
    return f'<c r="{ref}" t="inlineStr"><is><t>{text}</t></is></c>'


def _data(n=8, head=("키", "이름", "값")):
    """1행 머리글 + n-1 행(키 1002~, 값은 행 번호)."""
    out = "".join(_s(f"{c}1", t) for c, t in zip("ABC", head))
    return f'<row r="1">{out}</row>' + "".join(
        f'<row r="{r}"><c r="A{r}"><v>{1000 + r}</v></c>{_s(f"B{r}", f"n{r}")}<c r="C{r}"><v>{r}</v></c></row>'
        for r in range(2, n + 1))


def _table(path, *, n=8, ref=None, query=False, attrs="", rows=None, tail="", names="", formulas=()):
    """Data 시트에 표 '표1'(A1:C8), Other 시트에 수식들. query=True 면 외부 데이터 표."""
    ref = ref or f"A1:C{n}"
    parts = {T: f'<table xmlns="{NS}" id="1" name="표1" displayName="표1" ref="{ref}" {attrs}'
                f'{'tableType="queryTable"' if query else ''} totalsRowShown="0">'
                f'<autoFilter ref="{ref}"/><tableColumns count="3"><tableColumn id="1" name="키"/>'
                '<tableColumn id="2" name="이름"/><tableColumn id="3" name="값"/></tableColumns></table>'}
    if query:
        parts["xl/tables/_rels/table1.xml.rels"] = (
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="rId1" Type="{_R}/queryTable" Target="../queryTables/queryTable1.xml"/></Relationships>')
        parts["xl/queryTables/queryTable1.xml"] = f'<queryTable xmlns="{NS}" name="ExternalData_1" connectionId="1"/>'
        names += (f'<definedName name="ExternalData_1" localSheetId="0" hidden="1">Data!$A$1:$C${n}</definedName>'
                  '<definedName name="ExternalData_1" localSheetId="1" hidden="1">Other!$A$1:$C$9</definedName>')
    p = _book(path, rows=_data(n) if rows is None else rows, other="",
              tail=tail + '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>',
              rels=(("rId1", "table", "../tables/table1.xml"),), parts=parts,
              wb_tail=f"<definedNames>{names}</definedNames>" if names else "")
    if formulas:
        cells = "".join(f'<c r="{c}1"><f>{f}</f><v>0</v></c>' for c, f in zip("ABCDEFGH", formulas))
        _swap(p, "xl/worksheets/sheet2.xml", '<c r="A1"><v>1</v></c>', cells)
    return p


def _swap(path, part, old, new):
    with zipfile.ZipFile(path) as z:
        items = {n: z.read(n) for n in z.namelist()}
    text = items[part].decode()
    assert old in text
    items[part] = text.replace(old, new).encode()
    with zipfile.ZipFile(path, "w") as z:
        for n, d in items.items():
            z.writestr(n, d)


def _save(path, patches=None, deletes=(), rows=None, cols=(), **kw):
    info = {}
    xw._write_patches_to_file(path, patches or {}, rows, set(deletes), set(cols), "Data", info=info, **kw)
    return info


def _formulas(path):
    return re.findall(r"<f>([^<]*)</f>", _part(path, "xl/worksheets/sheet2.xml"))


def _defined(path):
    return dict(((n, i), t) for n, i, t in re.findall(
        r'<definedName name="([^"]+)"(?: localSheetId="(\d+)")?[^>]*>([^<]*)<', _part(path, "xl/workbook.xml")))


# ── W-1 새 행은 표 · 필터 안에 들어간다 ──────────────────────────────────────

@pytest.mark.parametrize("deletes,rows,want", [
    ((4, 7), NEW, "A1:C8"),                              # 지우고 붙인다(v238 에서 표 밖으로 밀리던 경우)
    ((), NEW, "A1:C10"),                                 # 붙이기만(v237 부터 표 밖이던 경우)
    ((8,), NEW, "A1:C9"),
    (tuple(range(2, 9)), NEW, "A1:C3"),                  # 데이터를 모두 갈아 끼운다
    (tuple(range(2, 9)), NEW[:1], "A1:C2"),
    ((), [[(5, "표 밖 열")]], "A1:C8"),                   # 표의 열에 값이 없다
    ((), [[(2, "5"), (5, "x")], [(5, "y")]], "A1:C9"),
])
@pytest.mark.parametrize("query", [False, True])
def test_added_rows_join_the_table(tmp_path, deletes, rows, want, query):
    p = _table(tmp_path / "t.xlsx", query=query)
    _save(p, deletes=deletes, rows=rows)
    assert _attrs(p, "table", "ref", T) == [want]
    assert _attrs(p, "autoFilter", "ref", T) == [want]
    if query:                                            # 어긋나면 Excel 이 파일을 열지 못한다
        a, b = want.split(":")
        assert _defined(p)[("ExternalData_1", "0")] == f"Data!$A${a[1:]}:$C${b[1:]}"
        assert _defined(p)[("ExternalData_1", "1")] == "Other!$A$1:$C$9"


def test_rows_that_do_not_touch_the_table_stay_outside(tmp_path):
    below = _data() + f'<row r="10">{_s("A10", "아래 글")}</row>'
    p = _table(tmp_path / "b.xlsx", ref="A1:C8", rows=below)
    _save(p, deletes=[4], rows=NEW)
    assert _attrs(p, "table", "ref", T) == ["A1:C7"]
    # 요약 행이 있는 표 — 요약 행 아래에 붙은 행은 표의 데이터가 아니다
    p = _table(tmp_path / "s.xlsx", attrs='totalsRowCount="1"')
    _save(p, rows=NEW)
    assert _attrs(p, "table", "ref", T) == ["A1:C8"]
    # 병합 칸을 담은 표는 Excel 이 열지 못한다
    p = _table(tmp_path / "m.xlsx", tail='<mergeCells count="1"><mergeCell ref="A10:B11"/></mergeCells>')
    _save(p, rows=NEW)
    assert _attrs(p, "table", "ref", T) == ["A1:C8"]


@pytest.mark.parametrize("deletes,want", [((), "A1:C10"), ((3, 4), "A1:C8"), (tuple(range(2, 9)), "A1:C3")])
def test_added_rows_join_the_sheet_filter(tmp_path, deletes, want):
    p = _book(tmp_path / "f.xlsx", rows=_data(), tail='<autoFilter ref="A1:C8"/>', wb_tail=(
        '<definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Data!$A$1:$C$8'
        "</definedName></definedNames>"))
    _save(p, deletes=deletes, rows=NEW)
    assert _attrs(p, "autoFilter", "ref") == [want]
    assert _defined(p)[("_xlnm._FilterDatabase", "0")] == f"Data!$A$1:$C${want.split('C')[1]}"


# ── W-2 · W-3 표의 데이터 · 표 전체를 지운다 ─────────────────────────────────

def test_an_emptied_query_table_keeps_its_name_in_step(tmp_path):
    p = _table(tmp_path / "q.xlsx", query=True)
    _save(p, deletes=range(2, 9))
    assert _attrs(p, "table", "ref", T) == ["A1:C2"]
    assert _defined(p)[("ExternalData_1", "0")] == "Data!$A$1:$C$2"


def test_a_deleted_table_leaves_no_name_behind(tmp_path):
    """없어진 표의 이름이 수식에 남으면 Excel 이 파일을 열지 못한다 — #REF! 로 바꾸고 먼저 묻는다."""
    p = _table(tmp_path / "g.xlsx", query=True, names='<definedName name="범위">표1[값]</definedName>', formulas=(
        "SUM(표1[값])", "VLOOKUP(1,표1[#All],3,FALSE)", '"표1[값]"&amp;ROWS(표1[])',
        "표1!A1+SUM(표1 !A1:A3)", "'표1'!A1", "[1]!표1[값]", "표10[값]+다른표[표1]"))
    before = hashlib.sha256(open(p, "rb").read()).hexdigest()
    with pytest.raises(xw.RefBreaksError) as e:
        _save(p, deletes=range(1, 9), allow_ref_breaks=False)
    assert [b["cell"] for b in e.value.breaks] == ["A1", "B1", "C1", "이름 범위"]
    assert hashlib.sha256(open(p, "rb").read()).hexdigest() == before
    _save(p, deletes=range(1, 9))
    assert _formulas(p) == ["SUM(#REF!)", "VLOOKUP(1,#REF!,3,FALSE)", '"표1[값]"&amp;ROWS(#REF!)',
                            "표1!A1+SUM(표1 !A1:A3)", "'표1'!A1", "[1]!표1[값]", "표10[값]+다른표[표1]"]
    assert T not in _names(p) and "xl/queryTables/queryTable1.xml" not in _names(p)
    assert _defined(p) == {("범위", ""): "#REF!", ("ExternalData_1", "1"): "Other!$A$1:$C$9"}


def test_a_break_in_the_edited_sheet_names_the_old_cell(tmp_path):
    rows = _data() + '<row r="10"><c r="E10"><f>SUM(표1[값])</f><v>1</v></c></row>'
    p = _table(tmp_path / "s.xlsx", ref="A1:C8", rows=rows)
    assert [(b["sheet"], b["cell"]) for b in _save(p, deletes=range(1, 9))["ref_breaks"]] == [("Data", "E10")]


# ── W-4 표 머리글 ────────────────────────────────────────────────────────────

@pytest.mark.parametrize("new,name,spec", [
    ("새 값", "새 값", "새 값"), ("5", "5", "5"), ("가\n나", "가_x000a_나", "가\n나"),
    ("#a[b]'c", "#a[b]'c", "'#a'[b']''c"),
])
def test_an_overwritten_header_renames_the_column(tmp_path, new, name, spec):
    p = _table(tmp_path / "h.xlsx", formulas=(
        "SUM(표1[값])", "SUM(표1[[#This Row],[이름]:[값]])", "표1[[#Headers],[값]]", "다른표[값]"))
    _save(p, {"C1": new})
    root = rs.etree.fromstring(_part(p, T).encode())
    assert [c.get("name") for c in root.iter(f"{{{NS}}}tableColumn")] == ["키", "이름", name]
    cell = _part(p).split('<c r="C1"')[1].split("</c>")[0]
    assert cell.startswith(' t="inlineStr"')              # 숫자 칸으로 쓰면 Excel 이 열지 못한다
    assert _formulas(p) == [f"SUM(표1[{spec}])", f"SUM(표1[[#This Row],[이름]:[{spec}]])",
                            f"표1[[#Headers],[{spec}]]", "다른표[값]"]


def test_swapped_headers_are_fine(tmp_path):
    p = _table(tmp_path / "x.xlsx")
    _save(p, {"B1": "값", "C1": "이름"})
    assert _attrs(p, "tableColumn", "name", T) == ["키", "값", "이름"]


@pytest.mark.parametrize("patches,cols,word", [
    ({"C1": ""}, (), "빈 값으로"), ({"C1": "이름"}, (), "같은 표에"), ({}, ("B",), "빈 값으로")])
def test_a_header_excel_cannot_open_is_refused(tmp_path, patches, cols, word):
    p = _table(tmp_path / "r.xlsx")
    before = hashlib.sha256(open(p, "rb").read()).hexdigest()
    with pytest.raises(rs.TableEditError, match=word) as e:
        _save(p, patches, cols=cols)
    assert "표1" in str(e.value) and "병합 준비에서 제외" in str(e.value)
    assert hashlib.sha256(open(p, "rb").read()).hexdigest() == before
    assert not [f.name for f in tmp_path.iterdir() if "tmp_merge" in f.name]


def test_a_query_table_header_is_never_refused(tmp_path):
    """외부 데이터 표는 머리글이 열 이름과 달라도 열린다 — 전처럼 저장한다."""
    p = _table(tmp_path / "q.xlsx", query=True)
    _save(p, {"B1": "", "C1": "새 값"})
    assert _attrs(p, "tableColumn", "name", T) == ["키", "이름", "새 값"]


# ── W-5 · three-F1 끝에 빈 행이 남는 자리에 붙인다 ───────────────────────────

_TOP = f'<row r="1">{_s("A1", "ID")}</row><row r="2"><c r="A2"><v>1</v></c></row>'


@pytest.mark.parametrize("gap", ["", '<row r="3" ht="20"/>', '<row r="3"><c r="A3" s="0"/></row>'])
def test_a_new_row_goes_right_after_the_last_value(tmp_path, gap):
    p = _book(tmp_path / "e.xlsx", rows=_TOP + gap + '<row r="4"><c r="A4"><v>2</v></c></row>')
    _save(p, deletes=[4], rows=[[(0, "3")]])
    clear_values_cache()
    assert load_values_any(p, sheet_name="Data") == [["ID"], ["1"], ["3"]]


@pytest.mark.parametrize("cell", ['<c r="A3" t="str"><f>""</f><v></v></c>', '<c r="A3"><f>B1</f></c>'])
def test_a_row_with_only_an_empty_formula_is_kept(tmp_path, cell):
    p = _book(tmp_path / "f.xlsx", rows=_TOP + f'<row r="3">{cell}</row><row r="4"><c r="A4"><v>2</v></c></row>')
    _save(p, deletes=[4], rows=[[(0, "3")]])
    ws = openpyxl.load_workbook(p)["Data"]
    assert str(ws["A3"].value).startswith("=") and ws["A4"].value == 3


# ── engine-02 서식 번호가 없는 소스 칸 ───────────────────────────────────────

def _styled(path, code, cell):
    """B2 만 서식이 있을 수 있는 통합문서 — cellXfs 0 은 일반, 1 은 code."""
    p = _book(path, rows=f'<row r="1">{_s("A1", "ID")}</row><row r="2"><c r="A2"><v>1</v></c>{cell}</row>')
    with zipfile.ZipFile(p, "a") as z:
        z.writestr("xl/styles.xml", (
            f'<styleSheet xmlns="{NS}"><numFmts count="1"><numFmt numFmtId="170" formatCode="{code}"/></numFmts>'
            '<fonts count="1"><font/></fonts><fills count="1"><fill><patternFill/></fill></fills>'
            '<borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2">'
            '<xf numFmtId="0" xfId="0"/><xf numFmtId="170" xfId="0" applyNumberFormat="1"/></cellXfs></styleSheet>'))
    _swap(p, "[Content_Types].xml", "</Types>", '<Override PartName="/xl/styles.xml" ContentType="application/vnd.'
          'openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>')
    _swap(p, "xl/_rels/workbook.xml.rels", "</Relationships>",
          f'<Relationship Id="rId9" Type="{_R}/styles" Target="styles.xml"/></Relationships>')
    return p


@pytest.mark.parametrize("code", ["yyyy-mm-dd", "hh:mm:ss", "0.00%"])
@pytest.mark.parametrize("multi", [False, True])
def test_a_source_cell_without_a_style_is_general(tmp_path, code, multi):
    a = _styled(tmp_path / "a.xlsx", "0.0", '<c r="B2"><v>5</v></c>')
    b = _styled(tmp_path / "b.xlsx", code, '<c r="B2" s="1"><v>0.5</v></c>')
    src = ({"left": (a, "Data")}, None, {"B2": ("left", "B2")}) if multi else (a, "Data", {"B2": "B2"})
    xw._write_patches_to_file(b, {"B2": "5"}, [], set(), set(), "Data", *src)
    cell = openpyxl.load_workbook(b)["Data"]["B2"]
    assert (cell.value, cell.number_format) == (5, "General")


def test_a_missing_source_cell_keeps_the_target_format(tmp_path):
    a = _styled(tmp_path / "a.xlsx", "0.0", "")
    b = _styled(tmp_path / "b.xlsx", "0.00%", '<c r="B2" s="1"><v>0.5</v></c>')
    xw._write_patches_to_file(b, {"B2": "0.25"}, [], set(), set(), "Data", a, "Data", {"B2": "B2"})
    assert openpyxl.load_workbook(b)["Data"]["B2"].number_format == "0.00%"


# ── engine-03 calamine 이 못 읽는 오류값 ─────────────────────────────────────

def _calc_book(path, err, code="yyyy-mm-dd"):
    p = _styled(path, code, '<c r="B2" s="1"><v>46000</v></c><c r="C2" t="e"><v>#N/A</v></c>')
    _swap(p, "xl/worksheets/sheet1.xml", "</sheetData>",
          f'<row r="3"><c r="A3"><v>2</v></c><c r="B3" t="e"><v>{err}</v></c></row></sheetData>')
    return p


@pytest.mark.parametrize("err", ["#CALC!", "#SPILL!"])
def test_a_new_error_value_does_not_block_the_save(tmp_path, err):
    p = _calc_book(tmp_path / "c.xlsx", err)
    _save(p, {"A2": "바뀐 글"})
    assert f"<v>{err}</v>" in _part(p) and openpyxl.load_workbook(p)["Data"]["A2"].value == "바뀐 글"
    _save(p, {"B3": "고침"})                              # 저장 뒤에는 calamine 이 읽는다 — 읽는 도구가 갈린다
    assert openpyxl.load_workbook(p)["Data"]["B3"].value == "고침"


def test_a_date_can_be_merged_into_a_file_with_a_new_error_value(tmp_path):
    a = _styled(tmp_path / "a.xlsx", "yyyy-mm-dd", '<c r="B2" s="1"><v>46001</v></c>')
    p = _calc_book(tmp_path / "c.xlsx", "#CALC!")
    shown = load_values_any(a, sheet_name="Data")[1][1]
    xw._write_patches_to_file(p, {"B2": shown}, [], set(), set(), "Data", a, "Data", {"B2": "B2"})
    assert "<v>46001</v>" in _part(p)


def test_the_check_still_catches_a_wrong_value_there(tmp_path, monkeypatch):
    p = _calc_book(tmp_path / "c.xlsx", "#CALC!")
    real = xw._set_cell_value
    monkeypatch.setattr(xw, "_set_cell_value", lambda el, v, src=None: real(el, v + "!", src))
    with pytest.raises(ValueError, match="저장 결과를 확인하는 중 오류"):
        _save(p, {"A2": "바뀐 글"})


# ── 표의 데이터가 모두 지워질 때 (재검증 save-01 · 02 · 06) ─────────────────────

def test_a_totals_row_does_not_become_the_only_data_row(tmp_path):
    """요약 행 자리에 새 행이 들어가 Excel 이 열지 못하는 파일이 됐다 — 쓰지 않고 이유를 알린다."""
    p = _table(tmp_path / "t.xlsx", attrs='totalsRowCount="1"')
    before = open(p, "rb").read()
    with pytest.raises(rs.TableEditError, match="데이터 행이 모두 삭제"):
        xw._write_patches_to_file(p, {}, NEW, set(range(2, 8)), set(), "Data")
    assert open(p, "rb").read() == before


def test_two_tables_never_overlap(tmp_path):
    """위 표의 데이터가 모두 지워지면 바로 아래 붙은 표의 머리글 행까지 위 표에 들어갔다(Excel 이 열지 못한다)."""
    p = _table(tmp_path / "t.xlsx", ref="A1:C4")
    with zipfile.ZipFile(p) as z:
        items = {n: z.read(n).decode() for n in z.namelist()}
    items["xl/tables/table2.xml"] = items[T].replace("표1", "표2").replace('id="1" name="표2"', 'id="2" name="표2"') \
        .replace("A1:C4", "A5:C8")
    sheet, rels = "xl/worksheets/sheet1.xml", "xl/worksheets/_rels/sheet1.xml.rels"
    items[sheet] = items[sheet].replace('<tablePart r:id="rId1"/>', '<tablePart r:id="rId1"/><tablePart r:id="rId2"/>')
    items[rels] = items[rels].replace("</Relationships>", f'<Relationship Id="rId2" Type="{_R}/table" '
                                      'Target="../tables/table2.xml"/></Relationships>')
    with zipfile.ZipFile(p, "w") as z:
        for n, d in items.items():
            z.writestr(n, d)
    with pytest.raises(rs.TableEditError, match="다른 표와 겹쳐"):
        xw._write_patches_to_file(p, {}, None, {2, 3, 4}, set(), "Data")


def test_a_table_left_with_only_a_blank_row_is_dissolved(tmp_path):
    """머리글과 값 있는 행이 모두 지워지고 범위 안에 빈 행만 남으면 표가 아니다."""
    p = _table(tmp_path / "t.xlsx", ref="A1:C9")            # 9행은 빈 행
    xw._write_patches_to_file(p, {}, NEW, set(range(1, 9)), set(), "Data")
    assert T not in _names(p)


def test_a_3d_reference_is_not_a_table(tmp_path):
    fix = rs.TableRefs({"Data": None}, ["Data", "Other"]).fix
    assert fix("SUM(Data:Other!C8)+SUM(Data:'Other'!C8)") == "SUM(Data:Other!C8)+SUM(Data:'Other'!C8)"
    assert fix("SUM(Data[값])") == "SUM(#REF!)"
    assert rs.TableRefs({"Tbl": None}, ["Data"]).fix("SUM(Tbl:Data!C8)") == "SUM(#REF!:Data!C8)"
