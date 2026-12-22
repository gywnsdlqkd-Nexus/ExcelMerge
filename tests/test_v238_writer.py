# -*- coding: utf-8 -*-
"""행 삭제 저장 — 셀 말고 함께 움직여야 하는 것(v238, 백로그 gaps-02)과 <dimension>(merge_save-06).

병합 저장으로 행을 지우면 셀과 수식만 올라가고 메모·강조·병합 칸·유효성·링크·필터·표는 옛 행에 남아,
**다른 ID** 의 줄에 붙었다. 기대값은 Excel 16 에서 같은 행을 지워 저장한 결과와 대조해 정했다.
합성 데이터만 쓴다 — 부품을 직접 적어, 어느 부품이 어떻게 바뀌었는지 글자로 본다.
"""
import re
import zipfile

import openpyxl
import pytest
from lxml import etree

from excelmerge import row_shift as rs
from excelmerge import xlsx_writer as xw

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_ROOT = (f'<worksheet xmlns="{NS}" xmlns:r="{_R}" '
         'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x14ac xr" '
         'xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" '
         'xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" '
         'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" '
         'xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">')
_CT = {"xl/comments": "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml",
       "xl/threadedComments/": "application/vnd.ms-excel.threadedcomments+xml",
       "xl/persons/": "application/vnd.ms-excel.person+xml",
       "xl/tables/": "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml",
       "xl/drawings/drawing": "application/vnd.openxmlformats-officedocument.drawing+xml"}


def _rows(n=12, cols="ABCDEF"):
    """r 행의 A 열은 1000+r — 어느 줄이 어디로 갔는지 ID 로 확인한다."""
    return "".join(f'<row r="{r}">' + "".join(f'<c r="{c}{r}"><v>{1000 + r + i * 100}</v></c>'
                                              for i, c in enumerate(cols)) + "</row>"
                   for r in range(1, n + 1))


def _book(path, tail="", head="", rows=None, other=None, rels=(), parts=None, wb_tail=""):
    """시트 'Data'(+ 필요하면 'Other') 하나짜리 통합문서를 부품 글자로 만든다."""
    sheets = {"Data": f"{head}<sheetData>{_rows() if rows is None else rows}</sheetData>{tail}"}
    if other is not None:
        sheets["Other"] = f'<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>{other}'
    parts = dict(parts or {})
    over = "".join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.'
                   'openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                   for i in range(1, len(sheets) + 1))
    over += "".join(f'<Override PartName="/{p}" ContentType="{ct}"/>'
                    for p in parts for k, ct in _CT.items() if p.startswith(k))
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml",
                   '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                   '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                   '<Default Extension="xml" ContentType="application/xml"/>'
                   '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>'
                   '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.'
                   f'spreadsheetml.sheet.main+xml"/>{over}</Types>')
        pre = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        z.writestr("_rels/.rels", f'{pre}<Relationship Id="rId1" Type="{_R}/officeDocument" '
                                  'Target="xl/workbook.xml"/></Relationships>')
        z.writestr("xl/workbook.xml", f'<workbook xmlns="{NS}" xmlns:r="{_R}"><sheets>' + "".join(
            f'<sheet name="{n}" sheetId="{i}" r:id="rId{i}"/>' for i, n in enumerate(sheets, 1))
            + f"</sheets>{wb_tail}</workbook>")
        z.writestr("xl/_rels/workbook.xml.rels", pre + "".join(
            f'<Relationship Id="rId{i}" Type="{_R}/worksheet" Target="worksheets/sheet{i}.xml"/>'
            for i in range(1, len(sheets) + 1)) + "</Relationships>")
        for i, body in enumerate(sheets.values(), 1):
            z.writestr(f"xl/worksheets/sheet{i}.xml", f"{_ROOT}{body}</worksheet>")
        if rels:
            z.writestr("xl/worksheets/_rels/sheet1.xml.rels", pre + "".join(
                f'<Relationship Id="{i}" Type="{t if "://" in t else _R + "/" + t}" Target="{target}"/>'
                for i, t, target in rels) + "</Relationships>")
        for name, body in parts.items():
            z.writestr(name, body)
    return str(path)


def _part(path, name="xl/worksheets/sheet1.xml"):
    with zipfile.ZipFile(path) as z:
        return z.read(name).decode("utf-8")


def _names(path):
    with zipfile.ZipFile(path) as z:
        return set(z.namelist())


def _attrs(path, tag, attr, part="xl/worksheets/sheet1.xml"):
    return re.findall(rf'<(?:\w+:)?{tag}\b[^>]*?\b{attr}="([^"]*)"', _part(path, part))


def _rules(path, part="xl/worksheets/sheet1.xml"):
    """[(범위, 수식)] — 기본 조건부 서식."""
    root = etree.fromstring(_part(path, part).encode())
    return [(cf.get("sqref"), f.text) for cf in root.iter(f"{{{NS}}}conditionalFormatting")
            for f in cf.iter(f"{{{NS}}}formula")]


def _cf(sqref, formula, prio=1):
    return (f'<conditionalFormatting sqref="{sqref}"><cfRule type="expression" priority="{prio}">'
            f"<formula>{formula}</formula></cfRule></conditionalFormatting>")


def _delete(path, *rows, **kw):
    info = {}
    xw._write_patches_to_file(path, kw.pop("patches", {}), kw.pop("insert_rows", None),
                              set(rows), sheet_name="Data", info=info, **kw)
    return info


# ── 시트 안의 범위 ───────────────────────────────────────────────────────────

def test_everything_attached_to_an_id_follows_it(tmp_path):
    """백로그 재현 그대로: 5행을 지우면 8행(ID 1008)에 붙은 것이 모두 7행으로 간다."""
    p = _book(tmp_path / "a.xlsx", tail=(
        '<autoFilter ref="A1:F12"/><mergeCells count="1"><mergeCell ref="E8:F8"/></mergeCells>'
        + _cf("C8", "C8&gt;0")
        + '<dataValidations count="1"><dataValidation type="list" sqref="D8"><formula1>$A$8:$A$9</formula1>'
          '</dataValidation></dataValidations>'
          '<hyperlinks><hyperlink ref="B8" location="Data!A8"/></hyperlinks>'))
    _delete(p, 5)
    assert openpyxl.load_workbook(p)["Data"]["A7"].value == 1008
    assert _attrs(p, "mergeCell", "ref") == ["E7:F7"]
    assert _rules(p) == [("C7", "C7>0")]
    assert _attrs(p, "dataValidation", "sqref") == ["D7"] and "<formula1>$A$7:$A$8<" in _part(p)
    assert _attrs(p, "hyperlink", "ref") == ["B7"]
    assert _attrs(p, "hyperlink", "location") == ["Data!A8"]      # 글자 주소는 Excel 도 고치지 않는다
    assert _attrs(p, "autoFilter", "ref") == ["A1:F11"]


@pytest.mark.parametrize("ref,rows,want", [
    ("B4:B8", (5, 6), ["B4:B6"]),                # 안쪽이 줄어든다
    ("B4:C4", (4,), []),                         # 통째로 사라진다
    ("B4:B5", (5,), []),                         # 한 칸만 남으면 병합이 아니다
    ("B4:C5", (4,), ["B4:C4"]),
    ("B4:B8", (9,), ["B4:B8"]),                  # 아래쪽 삭제는 상관없다
])
def test_merged_cells(tmp_path, ref, rows, want):
    p = _book(tmp_path / "m.xlsx", tail=f'<mergeCells count="1"><mergeCell ref="{ref}"/></mergeCells>')
    _delete(p, *rows)
    assert _attrs(p, "mergeCell", "ref") == want
    assert _attrs(p, "mergeCells", "count") == (["1"] if want else [])   # 빈 묶음은 Excel 이 거부한다


def test_a_rule_that_looks_at_the_row_above_breaks_only_there(tmp_path):
    p = _book(tmp_path / "n.xlsx", tail=_cf("B2:B12", "B2=B1") + _cf("C2:C12", "$C2&gt;$C$8", 2))
    _delete(p, 5)
    got = dict(_rules(p))
    assert got == {"B2:B4 B6:B11": "B2=B1", "B5": "B5=#REF!", "C2:C11": "$C2>$C$7"}
    prio = _attrs(p, "cfRule", "priority")
    assert sorted(prio) == ["1", "2", "3"]                              # 겹치지 않게 다시 매긴다


def test_whole_column_rules_stay_whole(tmp_path):
    p = _book(tmp_path / "w.xlsx", tail=_cf("A2:A1048576", "A2=1"))
    _delete(p, 5)
    assert _rules(p) == [("A2:A1048576", "A2=1")]


def test_extension_rules_and_the_small_items(tmp_path):
    p = _book(tmp_path / "x.xlsx", head='<sheetViews><sheetView workbookViewId="0"><pane ySplit="3" '
              'topLeftCell="A4" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" '
              'activeCell="B6" sqref="B6"/></sheetView></sheetViews>', tail=(
        '<protectedRanges><protectedRange sqref="A8:A10" name="r"/></protectedRanges>'
        '<sortState ref="A2:F12"><sortCondition ref="A2:A12"/></sortState>'
        '<rowBreaks count="2" manualBreakCount="2"><brk id="1" man="1"/><brk id="8" man="1"/></rowBreaks>'
        '<ignoredErrors><ignoredError sqref="A8 A2" numberStoredAsText="1"/></ignoredErrors>'
        '<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings>'
        '<x14:conditionalFormatting><x14:cfRule type="expression" priority="1" '
        'id="{571C0088-0453-4EB5-BC09-1EA81698AFA3}"><xm:f>G8=$A$9</xm:f></x14:cfRule>'
        '<xm:sqref>G8:G9</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext>'
        '<ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"><x14:dataValidations count="1">'
        '<x14:dataValidation type="list"><x14:formula1><xm:f>Data!$A$8:$A$9</xm:f></x14:formula1>'
        '<xm:sqref>H2</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>'))
    _delete(p, 2)
    xml = _part(p)
    assert _attrs(p, "protectedRange", "sqref") == ["A7:A9"]
    assert _attrs(p, "sortState", "ref") == ["A2:F11"] and _attrs(p, "sortCondition", "ref") == ["A2:A11"]
    assert _attrs(p, "brk", "id") == ["7"] and _attrs(p, "rowBreaks", "manualBreakCount") == ["1"]
    assert _attrs(p, "ignoredError", "sqref") == ["A7"]
    assert "<xm:f>G7=$A$8</xm:f>" in xml and "<xm:sqref>G7:G8</xm:sqref>" in xml
    assert "x14:dataValidation" not in xml and "CCE6A557" not in xml     # 하나뿐이던 유효성 칸이 지워졌다
    assert _attrs(p, "pane", "ySplit") == ["2"] and _attrs(p, "pane", "topLeftCell") == ["A3"]


def test_selection_never_points_below_the_data(tmp_path):
    p = _book(tmp_path / "v.xlsx", head='<sheetViews><sheetView topLeftCell="A9" workbookViewId="0">'
                                        '<selection activeCell="C12" sqref="C12"/></sheetView></sheetViews>')
    _delete(p, *range(5, 13))
    assert _attrs(p, "sheetView", "topLeftCell") == ["A4"]
    assert _attrs(p, "selection", "activeCell") == ["C4"]


def test_deleting_the_filter_header_removes_the_filter(tmp_path):
    rows = _rows().replace('<row r="6">', '<row r="6" hidden="1">')
    p = _book(tmp_path / "f.xlsx", rows=rows, head='<sheetPr filterMode="1"/>',
              tail='<autoFilter ref="A2:F12"><filterColumn colId="0"/></autoFilter>',
              wb_tail='<definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" '
                      'hidden="1">Data!$A$2:$F$12</definedName></definedNames>')
    _delete(p, 2)
    assert "autoFilter" not in _part(p) and "filterMode" not in _part(p) and "hidden" not in _part(p)
    assert "_FilterDatabase" not in _part(p, "xl/workbook.xml")


def test_other_sheets_rules_that_point_here_follow(tmp_path):
    p = _book(tmp_path / "o.xlsx", other=_cf("A1:A3", "A1=Data!$A$8")
              + '<dataValidations count="1"><dataValidation type="list" sqref="B1"><formula1>'
                'Data!$A$8:$A$9</formula1></dataValidation></dataValidations>')
    _delete(p, 5)
    two = "xl/worksheets/sheet2.xml"
    assert _rules(p, two) == [("A1:A3", "A1=Data!$A$7")]
    assert "<formula1>Data!$A$7:$A$8<" in _part(p, two)


def test_an_unrelated_other_sheet_keeps_its_bytes(tmp_path):
    p = _book(tmp_path / "ob.xlsx", other=_cf("A5:A9", "A5=1"))
    before = _part(p, "xl/worksheets/sheet2.xml")
    _delete(p, 5)
    assert _part(p, "xl/worksheets/sheet2.xml") == before


# ── 딸린 부품 ────────────────────────────────────────────────────────────────

def _vml(rows):
    return ('<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
            'xmlns:x="urn:schemas-microsoft-com:office:excel">' + "".join(
                f'<v:shape id="_x0000_s{1025 + r}" type="#_x0000_t202"><x:ClientData ObjectType="Note">'
                f"<x:Anchor>2, 15, {r - 2}, 2, 4, 31, {r + 2}, 1</x:Anchor><x:Row>{r - 1}</x:Row>"
                "<x:Column>1</x:Column></x:ClientData></v:shape>" for r in rows) + "</xml>")


def _note_book(path):
    notes = "".join(f'<comment ref="B{r}" authorId="0"><text><t>memo {1000 + r}</t></text></comment>'
                    for r in (3, 5, 8))
    tid = "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment"
    return _book(path, tail='<legacyDrawing r:id="rId1"/>', rels=(
        ("rId1", "vmlDrawing", "../drawings/vmlDrawing1.vml"), ("rId2", "comments", "../comments1.xml"),
        ("rId3", tid, "../threadedComments/threadedComment1.xml")), parts={
        "xl/drawings/vmlDrawing1.vml": _vml((3, 5, 8)),
        "xl/comments1.xml": f'<comments xmlns="{NS}"><authors><author>QA</author></authors>'
                            f"<commentList>{notes}</commentList></comments>",
        "xl/threadedComments/threadedComment1.xml":
            '<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">'
            '<threadedComment ref="B5" id="{A}"><text>a</text></threadedComment>'
            '<threadedComment ref="B5" id="{B}" parentId="{A}"><text>re</text></threadedComment>'
            '<threadedComment ref="B8" id="{C}"><text>c</text></threadedComment></ThreadedComments>'})


def test_notes_follow_their_row_and_leave_with_it(tmp_path):
    p = _note_book(tmp_path / "c.xlsx")
    _delete(p, 5)
    assert _attrs(p, "comment", "ref", "xl/comments1.xml") == ["B3", "B7"]
    assert _attrs(p, "threadedComment", "ref", "xl/threadedComments/threadedComment1.xml") == ["B7"]
    vml = _part(p, "xl/drawings/vmlDrawing1.vml")
    assert re.findall(r"<x:Row>(\d+)<", vml) == ["2", "6"]
    assert re.findall(r"<x:Anchor>([^<]*)<", vml) == ["2, 15, 1, 2, 4, 31, 5, 1", "2, 15, 5, 2, 4, 31, 9, 1"]
    ws = openpyxl.load_workbook(p)["Data"]
    assert {ws.cell(r, 1).value: ws.cell(r, 2).comment.text for r in (3, 7)} == {
        1003: "memo 1003", 1008: "memo 1008"}


def test_parts_above_the_deleted_row_keep_their_bytes(tmp_path):
    p = _note_book(tmp_path / "cb.xlsx")
    keep = ("xl/comments1.xml", "xl/drawings/vmlDrawing1.vml", "xl/threadedComments/threadedComment1.xml")
    before = [_part(p, n) for n in keep]
    _delete(p, 12)
    assert [_part(p, n) for n in keep] == before


def test_notes_written_by_openpyxl_move_too(tmp_path):
    """openpyxl 은 그림 부품의 접두사를 x: 가 아니라 ns2: 로 쓴다."""
    from openpyxl.comments import Comment
    wb = openpyxl.Workbook()
    wb.active.title = "Data"
    for r in range(1, 10):
        wb.active.append([r, r])
    wb.active["B8"].comment = Comment("m", "QA")
    p = str(tmp_path / "op.xlsx")
    wb.save(p)
    _delete(p, 5)
    vml = next(n for n in _names(p) if n.endswith(".vml"))
    assert re.findall(r"Row>(\d+)<", _part(p, vml)) == ["6"]


def _drawing(edit, r1, r2, off=100):
    return ('<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">'
            f'<xdr:twoCellAnchor editAs="{edit}"><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff>'
            f"<xdr:row>{r1 - 1}</xdr:row><xdr:rowOff>{off}</xdr:rowOff></xdr:from><xdr:to><xdr:col>3</xdr:col>"
            f"<xdr:colOff>0</xdr:colOff><xdr:row>{r2 - 1}</xdr:row><xdr:rowOff>{off}</xdr:rowOff></xdr:to>"
            '<xdr:sp macro="" textlink=""/><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>')


@pytest.mark.parametrize("edit,rows,want", [
    ("twoCell", (5,), [("6", "100"), ("8", "100")]),         # 아래 칸이 올라온 만큼
    ("twoCell", (9,), [("7", "100"), ("8", "100")]),         # 가운데가 지워지면 줄어든다
    ("twoCell", (8,), [("7", "0"), ("8", "100")]),           # 윗변의 행이 지워지면 다음 행 맨 위로
    ("twoCell", (8, 9, 10), None),                        # 덮던 칸이 다 지워지면 도형도 사라진다
    ("oneCell", (9,), [("7", "100"), ("9", "100")]),         # 크기는 그대로
    ("absolute", (5,), [("7", "100"), ("9", "100")]),        # 화면 자리 그대로
])
def test_shapes(tmp_path, edit, rows, want):
    # 8행~10행 자리의 도형(파일에는 0부터 센 7~9)
    p = _book(tmp_path / "d.xlsx", tail='<drawing r:id="rId1"/>',
              rels=(("rId1", "drawing", "../drawings/drawing1.xml"),),
              parts={"xl/drawings/drawing1.xml": _drawing(edit, 8, 10)})
    _delete(p, *rows)
    xml = _part(p, "xl/drawings/drawing1.xml")
    got = list(zip(re.findall(r"<xdr:row>(\d+)<", xml), re.findall(r"<xdr:rowOff>(\d+)<", xml)))
    assert got == (want or [])
    assert ("twoCellAnchor" in xml) == bool(want)


def _table_book(path, extra_rows="", other=None):
    rows = _rows().replace('<c r="A3"><v>1003</v></c>', '<c r="A3" t="inlineStr"><is><t>k</t></is></c>') \
                  .replace('<c r="B3"><v>1103</v></c>', '<c r="B3" t="inlineStr"><is><t>v</t></is></c>')
    return _book(path, rows=rows, other=other, tail='<tableParts count="1"><tablePart r:id="rId1"/></tableParts>',
                 rels=(("rId1", "table", "../tables/table1.xml"),), parts={
        "xl/tables/table1.xml": f'<table xmlns="{NS}" id="1" name="Tbl" displayName="Tbl" ref="A3:B8" '
                                'totalsRowShown="0"><autoFilter ref="A3:B8"/><tableColumns count="2">'
                                '<tableColumn id="1" name="k"/><tableColumn id="2" name="v"/></tableColumns></table>'})


@pytest.mark.parametrize("rows,ref,flt,header", [
    ((1,), "A2:B7", ["A2:B7"], []), ((5,), "A3:B7", ["A3:B7"], []), ((10,), "A3:B8", ["A3:B8"], []),
    ((3,), "A3:B7", [], ["0"]),                   # 머리글이 지워졌다 → 머리글 없는 표(Excel 은 막는 조작)
    ((4, 5, 6, 7, 8), "A3:B4", ["A3:B4"], []),    # 데이터가 다 지워져도 데이터 자리 한 줄은 있어야 한다
])
def test_tables(tmp_path, rows, ref, flt, header):
    p = _table_book(tmp_path / "t.xlsx")
    _delete(p, *rows)
    t = "xl/tables/table1.xml"
    assert _attrs(p, "table", "ref", t) == [ref]
    assert _attrs(p, "autoFilter", "ref", t) == flt
    assert _attrs(p, "table", "headerRowCount", t) == header


def test_a_fully_deleted_table_is_unlinked(tmp_path):
    p = _table_book(tmp_path / "tg.xlsx")
    _delete(p, *range(3, 9))
    assert "xl/tables/table1.xml" not in _names(p) and "tablePart" not in _part(p)
    assert "table1" not in _part(p, "[Content_Types].xml")
    assert openpyxl.load_workbook(p)["Data"]["A3"].value == 1009


def test_a_part_we_cannot_read_does_not_block_the_save(tmp_path):
    p = _note_book(tmp_path / "bad.xlsx")
    with zipfile.ZipFile(p) as z:
        items = {n: z.read(n) for n in z.namelist()}
    items["xl/comments1.xml"] = b"<comments"
    with zipfile.ZipFile(p, "w") as z:
        for n, d in items.items():
            z.writestr(n, d)
    _delete(p, 5)
    assert "<v>1008</v>" in _part(p).split('<row r="7"')[1].split("</row>")[0]
    assert _part(p, "xl/comments1.xml") == "<comments"


# ── 함께 저장할 때 ───────────────────────────────────────────────────────────

def test_delete_with_added_rows_and_a_removed_column(tmp_path):
    p = _book(tmp_path / "mix.xlsx", head='<dimension ref="A1:F12"/>',
              tail='<mergeCells count="1"><mergeCell ref="A8:A9"/></mergeCells>')
    _delete(p, 5, insert_rows=[[(0, "2001"), (1, "x")], [(0, "2002"), (1, "y")]], delete_col_letters={"F"})
    ws = openpyxl.load_workbook(p)["Data"]
    assert ws["A7"].value == 1008 and str(ws["A12"].value) == "2001" and str(ws["A13"].value) == "2002"
    assert _attrs(p, "mergeCell", "ref") == ["A7:A8"]
    assert _attrs(p, "dimension", "ref") == ["A1:E13"]


def test_namespace_declarations_survive(tmp_path):
    p = _book(tmp_path / "ns.xlsx", tail=_cf("B2:B12", "B2=B1"))
    _delete(p, 5)
    head = re.search(r"<worksheet[^>]*>", _part(p)).group(0)
    assert 'mc:Ignorable="x14ac xr"' in head and "xmlns:x14ac=" in head and "xmlns:xr=" in head


# ── 수식 속 좌표처럼 생긴 이름 ───────────────────────────────────────────────

@pytest.mark.parametrize("formula,want", [
    ("LOG10(A5)", "LOG10(A4)"), ("DEC2BIN(A5)", "DEC2BIN(A4)"), ("LOG10(A5)+LOG10", "LOG10(A4)+LOG9"),
    ("SUM(Tbl[U5])+U5", "SUM(Tbl[U5])+U4"), ("Tbl[[#This Row],[A5]]*A5", "Tbl[[#This Row],[A5]]*A4"),
    ("A5#+A5%", "A4#+A4%"), ("SUM(A5:A9)", "SUM(A4:A8)"),
])
def test_function_and_table_names_are_not_references(formula, want):
    assert xw._rewrite_formula_rows(formula, {3}, "Data") == want


def test_a_formula_with_log10_survives_the_save(tmp_path):
    rows = _rows() + '<row r="13"><c r="A13"><f>LOG10(A8)</f><v>3</v></c></row>'
    p = _book(tmp_path / "log.xlsx", rows=rows)
    _delete(p, 5)
    assert "<f>LOG10(A7)</f>" in _part(p)


# ── <dimension> ──────────────────────────────────────────────────────────────

def _read_only_ids(path):
    wb = openpyxl.load_workbook(path, read_only=True)
    try:
        return [str(r[0]) for r in wb["Data"].iter_rows(values_only=True) if r and r[0] is not None]
    finally:
        wb.close()


def test_added_rows_are_visible_to_read_only_readers(tmp_path):
    p = _book(tmp_path / "dim.xlsx", head='<dimension ref="A1:F12"/>')
    xw._write_patches_to_file(p, {}, [[(0, "2001"), (1, "x")]], None, sheet_name="Data")
    assert _attrs(p, "dimension", "ref") == ["A1:F13"]
    assert _read_only_ids(p)[-1] == "2001"


def test_dimension_shrinks_with_deleted_rows_and_is_not_invented(tmp_path):
    p = _book(tmp_path / "ds.xlsx", head='<dimension ref="A1:F12"/>')
    _delete(p, 5, 6)
    assert _attrs(p, "dimension", "ref") == ["A1:F10"]
    q = _book(tmp_path / "dn.xlsx")
    _delete(q, 5)
    assert "dimension" not in _part(q)


def test_a_plain_value_edit_leaves_the_dimension_alone(tmp_path):
    p = _book(tmp_path / "dv.xlsx", head='<dimension ref="A1:Z99"/>')
    xw._write_patches_to_file(p, {"B2": "x"}, sheet_name="Data")
    assert _attrs(p, "dimension", "ref") == ["A1:Z99"]


# ── 규칙 나누기를 전수 계산과 대조 ───────────────────────────────────────────

@pytest.mark.parametrize("formula", ["B{0}=B{-1}", "SUM(B{0}:B{2})>1", "SUM(B$2:B{0})>1", "B{0}>$B$7", "B{3}=$B{1}"])
@pytest.mark.parametrize("dead", [(5,), (2, 3), (4, 6, 9), (2, 12), (7,)])
def test_split_rules_equal_the_per_cell_rewrite(formula, dead):
    """나눈 규칙을 칸마다 풀면, 칸 하나하나의 수식을 따로 고친 것과 같아야 한다."""
    def at(r):
        return re.sub(r"\{(-?\d+)\}", lambda m: str(r + int(m.group(1))), formula)
    dele = rs.Deleted(dead)
    parts = rs._split_rule([at(3)], [("B", 3, "B", 12)], dele, True, "Data", None)
    got = {}
    for (text,), areas in parts:
        top = min(a[1] for a in areas)
        for _c, r1, _d, r2 in areas:
            for r in range(r1, r2 + 1):
                assert r not in got
                got[r] = xw._translate(text, f"B{top}", f"B{r}")
    want = {dele.shift(r): xw._rewrite_formula_rows(at(r), set(dead), "Data")
            for r in range(3, 13) if r not in dead}
    assert got == want
