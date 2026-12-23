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

from excelmerge import row_shift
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
    ("a_x41_b", "a_x41_b"),                     # 그 꼴이 아니면 그대로
])
def test_text_is_escaped_like_excel(tmp_path, text, stored):
    src = _xlsx(tmp_path / "b.xlsx", ROWS)
    out = _save(src, tmp_path, {"B2": text}, insert_rows=_new(["K9", text]))
    root = etree.fromstring(_part(out, SHEET))
    got = {c.get("r"): c.findtext("m:is/m:t", namespaces=NS) for c in root.iter(f"{{{NS['m']}}}c")}
    assert got["B2"] == got["B7"] == stored
    assert _rows(out)[1][1] == _rows(out)[6][1] == text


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


# ── 3) 남은 메타데이터 · 데이터 표 ──────────────────────────────────────────

def test_a_replaced_error_cell_drops_its_metadata(tmp_path):
    src = _edit(_xlsx(tmp_path / "b.xlsx", ROWS),
                {SHEET: ('<c r="C3" t="n"><v>2</v>', '<c r="C3" t="e" cm="1" vm="1"><v>#VALUE!</v>')})
    out = _save(src, tmp_path, {"C3": "77"})
    cell = re.search(rb'<c r="C3"[^>]*>', _part(out, SHEET)).group(0)
    assert b"vm=" not in cell and b"cm=" not in cell


@pytest.mark.parametrize("delete, want", [
    ({2}, {"r1": "G11", "r2": "G12"}),
    ({3}, {"r1": "G11", "r2": "G12"}),
    ({12}, {"r1": "G12", "r2": "G12", "del1": "1"}),       # 입력 셀이 지워지면 Excel 처럼 표시만 한다
    ({12, 13}, {"r1": "G12", "r2": "G13", "del1": "1", "del2": "1"}),
])
def test_data_table_inputs_follow_removed_rows(tmp_path, delete, want):
    def build(wb):
        ws = wb["Data"]
        ws["G12"], ws["G13"], ws["F4"], ws["G4"] = 3, 4, 1, 12
    src = _xlsx(tmp_path / "b.xlsx", ROWS, build)
    xml = _part(src, SHEET).decode()
    cell = re.search(r'<c r="G4"[^>]*>', xml).group(0)
    _edit(src, {SHEET: (cell, cell + '<f t="dataTable" ref="G4:I6" dt2D="1" dtr="1" r1="G12" r2="G13"/>')})
    out = _save(src, tmp_path, delete_row_nums=delete)
    f = next(etree.fromstring(_part(out, SHEET)).iter(f"{{{NS['m']}}}f"))
    assert {k: f.get(k) for k in ("r1", "r2", "del1", "del2") if f.get(k)} == want
