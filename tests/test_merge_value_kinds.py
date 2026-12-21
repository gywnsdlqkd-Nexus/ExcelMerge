# -*- coding: utf-8 -*-
"""병합 저장이 **값의 종류**를 바꾸지 않는다 — 소스 칸의 값을 그 종류 그대로 옮긴다.

검수(2026-12-21)에서 나온 것:
  · 글자 '=== 공지 ===' · '=> …' 가 수식 <f> 로 쓰여 값이 사라지고 Excel 이 파일을 못 열었다.
  · 날짜가 글자 '3000-01-01' 로, 논리값이 글자 'true' 로, 글자 '10' 이 숫자 10 으로 바뀌었다.
  · 앞뒤 공백 글자를 t="str" 로 써서 Excel 이 공백을 잘라 읽었다.
저장 뒤 다시 비교는 이 차이를 못 잡는다(로더가 같은 글자로 읽는다) — 그래서 파일의 셀 종류를
직접 본다. 모두 합성 데이터다(공개 저장소 — 실데이터 금지).
"""
import datetime
import re
import zipfile

import openpyxl
import pytest

from excelmerge.constants import DIR_A2B
from excelmerge.diff3_engine import SRC_LEFT, SRC_RIGHT, compute_diff3, match_columns3
from excelmerge.diff3_workers import write_merge3
from excelmerge.diff_engine import compute_diff, match_columns
from excelmerge.loaders import clear_values_cache, load_values_any
from excelmerge.staging import stageable_cells
from excelmerge.workers import StagedMergeWorker
from excelmerge.xlsx_writer import _set_cell_value, _TAG_C, etree

DATE = datetime.datetime(3000, 1, 1)
# (ID, 소스 값, openpyxl 로 되읽을 때 기대 값, 기대 data_type)
CASES = [
    ("eq", "=== 공지 ===", "=== 공지 ===", "s"),
    ("arrow", "=> Combination 테이블 GroupID 데이터 적용", "=> Combination 테이블 GroupID 데이터 적용", "s"),
    ("num_text", "10", "10", "s"),
    ("lead0", "007", "007", "s"),
    ("num", 10, 10, "n"),
    ("float", 0.1, 0.1, "n"),
    ("date", DATE, DATE, "d"),
    ("bool", True, True, "b"),
    ("err", "#N/A", "#N/A", "e"),
    ("lead_ws", "  앞공백", "  앞공백", "s"),
    ("tail_ws", "끝공백  ", "끝공백  ", "s"),
    ("newline", "줄\n바꿈", "줄\n바꿈", "s"),
]


def _book(path, rows, formulas=None):
    """rows = [(ID, 값)] 아래 B열. 날짜 칸에는 날짜 서식. formulas = {좌표: 셀 XML} 로 바꿔 끼운다."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["ID", "V"])
    for i, (k, v) in enumerate(rows, start=2):
        ws.cell(i, 1, k)
        c = ws.cell(i, 2, v)
        if isinstance(v, str) and v.startswith("=") and v != "#N/A":
            c.data_type = "s"                 # 수식이 아니라 글자
        if isinstance(v, datetime.datetime):
            c.number_format = "yyyy/mm/dd hh:mm"
    wb.save(str(path))
    if formulas:
        _splice(path, formulas)
    return str(path)


def _splice(path, cells):
    """시트 XML 의 셀을 통째로 바꿔 끼운다(openpyxl 은 수식 캐시 값을 못 쓴다)."""
    with zipfile.ZipFile(path) as z:
        members = {n: z.read(n) for n in z.namelist()}
    name = "xl/worksheets/sheet1.xml"
    xml = members[name].decode("utf-8")
    for ref, new in cells.items():
        xml, n = re.subn(r'<c r="%s"[^>]*?(?:/>|>.*?</c>)' % ref, new, xml, count=1)
        assert n == 1, ref
    members[name] = xml.encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in members.items():
            z.writestr(n, d)


def _sheet_xml(path):
    with zipfile.ZipFile(path) as z:
        return z.read("xl/worksheets/sheet1.xml").decode("utf-8")


def _cells(path):
    return {c.get("r"): c for c in etree.fromstring(_sheet_xml(path).encode()).iter(_TAG_C)}


def _two_way_save(pa, pb, direction=DIR_A2B, rows=None):
    clear_values_cache()
    a, b = load_values_any(pa, None, "Data"), load_values_any(pb, None, "Data")
    cm = match_columns(a, b)
    m, meta = compute_diff(a, b, key_col=0, key_row=0, col_meta=cm)
    cells = set()
    for r in range(len(m)):
        if rows is None or r in rows:
            cells |= stageable_cells(m, {(r, c) for c in range(len(m[r]))})
    staged = {c: direction for c in cells}
    target, source = (pb, pa) if direction == DIR_A2B else (pa, pb)
    w = StagedMergeWorker(pa if target == pa else "", pb if target == pb else "",
                          m, meta, staged, "Data", source, "Data", cm)
    out = {}
    w.done.connect(lambda n: out.setdefault("done", n))
    w.error.connect(lambda e: out.setdefault("error", e))
    w.run()
    assert "error" not in out, out.get("error")
    return out["done"]


@pytest.fixture
def pair(tmp_path):
    a = _book(tmp_path / "a.xlsx",
              [(k, v) for k, v, _x, _t in CASES] + [("f_str", "x"), ("f_num", 0), ("f_bool", 0)],
              formulas={"B14": '<c r="B14" t="str"><f>"a"&amp;"b"</f><v>ab</v></c>',
                        "B15": '<c r="B15"><f>1+1</f><v>2</v></c>',
                        "B16": '<c r="B16" t="b"><f>1=1</f><v>1</v></c>'})
    b = _book(tmp_path / "b.xlsx",
              [(k, "old") for k, _v, _x, _t in CASES] + [("f_str", "old"), ("f_num", "old"),
                                                         ("f_bool", "old")])
    return a, b


def test_overwritten_cells_keep_the_source_kind(pair):
    a, b = pair
    _two_way_save(a, b)
    ws = openpyxl.load_workbook(b)["Data"]
    got = {ws.cell(r, 1).value: ws.cell(r, 2) for r in range(2, ws.max_row + 1)}
    for k, _v, want, dtype in CASES:
        cell = got[k]
        assert cell.value == want, (k, cell.value)
        if dtype == "d":
            assert cell.is_date, (k, cell.number_format)
        else:
            assert cell.data_type == dtype, (k, cell.data_type)
    # 수식 칸은 계산값을 캐시의 종류 그대로 — 글자 / 숫자 / 논리값
    assert (got["f_str"].value, got["f_str"].data_type) == ("ab", "s")
    assert (got["f_num"].value, got["f_num"].data_type) == (2, "n")
    assert (got["f_bool"].value, got["f_bool"].data_type) == (True, "b")


def test_no_formula_is_written_and_spaces_are_preserved(pair):
    a, b = pair
    _two_way_save(a, b)
    cells = _cells(b)
    assert not [r for r, c in cells.items() if c.find("{*}f") is not None], "병합이 수식을 만들었다"
    # 앞뒤 공백 글자는 인라인 문자열 + xml:space="preserve"
    xml_space = "{http://www.w3.org/XML/1998/namespace}space"
    for ref in ("B11", "B12"):
        t = cells[ref].find("{*}is/{*}t")
        assert cells[ref].get("t") == "inlineStr" and t is not None, ref
        assert t.get(xml_space) == "preserve", ref
    # 가운데 줄바꿈만 있는 글자는 xml:space 없이 그대로 — Excel 은 그대로 읽고(숨은 Excel 실측),
    # 붙이면 네이티브 저장 검사가 거절해 strict 자체 점검이 실패했다(Data_MailBox_CS).
    t = cells["B13"].find("{*}is/{*}t")
    assert cells["B13"].get("t") == "inlineStr" and t is not None
    assert t.text == "줄\n바꿈" and t.get(xml_space) is None
    # 날짜는 일련번호(숫자) + 날짜 서식, 오류값은 t="e"
    assert cells["B8"].get("t") is None and cells["B8"].findtext("{*}v") == "401769"
    assert cells["B10"].get("t") == "e" and cells["B10"].findtext("{*}v") == "#N/A"


def test_inserted_rows_keep_the_source_kind(tmp_path):
    """대상에 없는 행(새 행)도 같은 규칙 — 날짜는 날짜, '=' 글자는 글자."""
    a = _book(tmp_path / "a.xlsx", [("k1", "same"), ("k2", DATE), ("k3", "=== 공지 ==="),
                                    ("k4", True)])
    b = _book(tmp_path / "b.xlsx", [("k1", "same")])
    _two_way_save(a, b)
    ws = openpyxl.load_workbook(b)["Data"]
    rows = {ws.cell(r, 1).value: ws.cell(r, 2) for r in range(2, ws.max_row + 1)}
    assert rows["k2"].is_date and rows["k2"].value == DATE
    assert (rows["k3"].value, rows["k3"].data_type) == ("=== 공지 ===", "s")
    assert (rows["k4"].value, rows["k4"].data_type) == (True, "b")
    assert "<f>" not in _sheet_xml(b)


def test_three_way_save_keeps_the_source_kind(tmp_path):
    """3파일 저장(write_merge3)도 같은 저장 함수를 쓴다 — 왼쪽 값의 종류가 그대로 간다."""
    base = _book(tmp_path / "b.xlsx", [("k1", "x"), ("k2", "x"), ("k3", "x")])
    left = _book(tmp_path / "l.xlsx", [("k1", DATE), ("k2", "=> 화살표"), ("k3", "10")])
    right = _book(tmp_path / "r.xlsx", [("k1", "x"), ("k2", "x"), ("k3", "x")])
    clear_values_cache()
    data = [load_values_any(p, None, "Data") for p in (left, base, right)]
    cm = match_columns3(*data, 0)
    m, meta = compute_diff3(*data, 0, 0, cm)
    decisions = {(r, 1): SRC_LEFT for r in range(1, 4)}
    out = str(tmp_path / "out.xlsx")
    write_merge3(base, out, [("Data", m, meta, cm, decisions)], {SRC_LEFT: left, SRC_RIGHT: right})
    ws = openpyxl.load_workbook(out)["Data"]
    assert ws["B2"].is_date and ws["B2"].value == DATE
    assert (ws["B3"].value, ws["B3"].data_type) == ("=> 화살표", "s")
    assert (ws["B4"].value, ws["B4"].data_type) == ("10", "s")


def test_without_source_info_equals_text_is_still_text():
    """소스 칸을 못 읽는 경로(CSV·JSON 소스)에서도 '=' 글자를 수식으로 쓰지 않는다."""
    c = etree.Element(_TAG_C)
    _set_cell_value(c, "=1+2")
    assert c.get("t") == "inlineStr" and c.find("{*}f") is None
    assert c.findtext("{*}is/{*}t") == "=1+2"
    c = etree.Element(_TAG_C)
    _set_cell_value(c, "12")                      # 짐작 규칙은 그대로 — 되읽어 같은 숫자
    assert c.get("t") is None and c.findtext("{*}v") == "12"
    c = etree.Element(_TAG_C)
    _set_cell_value(c, "12", ("s", None))         # 소스가 글자면 글자
    assert c.get("t") == "inlineStr"


@pytest.mark.parametrize("src_1904", [True, False])
def test_dates_move_between_1900_and_1904_date_systems(tmp_path, src_1904):
    """소스와 대상의 날짜 체계(workbookPr date1904)가 다르면 날짜 일련번호를 1462 만큼 고친다. 그대로 옮기면
    날짜가 4년 어긋나 저장 검증이 같은 저장의 다른 칸까지 통째로 막았다(검수 보완 2회차 F3). 숫자 칸은 그대로."""
    from openpyxl.utils.datetime import CALENDAR_MAC_1904
    when = datetime.datetime(2026, 12, 21)

    def book(path, rows, is_1904):
        wb = openpyxl.Workbook()
        if is_1904:
            wb.epoch = CALENDAR_MAC_1904
        ws = wb.active
        ws.title = "Data"
        ws.append(["ID", "V"])
        for k, v in rows:
            ws.append([k, v])
            if isinstance(v, datetime.datetime):
                ws.cell(ws.max_row, 2).number_format = "yyyy-mm-dd"
        wb.save(str(path))
        return str(path)

    a = book(tmp_path / "a.xlsx", [("k1", when), ("k2", 5), ("k3", DATE)], src_1904)
    b = book(tmp_path / "b.xlsx", [("k1", "old"), ("k2", "old")], not src_1904)
    _two_way_save(a, b)
    wb = openpyxl.load_workbook(b)
    ws = wb["Data"]
    rows = {ws.cell(r, 1).value: ws.cell(r, 2) for r in range(2, ws.max_row + 1)}
    assert rows["k1"].is_date and rows["k1"].value == when
    assert rows["k3"].is_date and rows["k3"].value == DATE
    assert (rows["k2"].value, rows["k2"].data_type) == (5, "n")


@pytest.mark.parametrize("src_1904", [True, False])
def test_time_and_duration_cells_keep_their_number_across_date_systems(tmp_path, src_1904):
    """날짜 체계 보정은 날짜 부분(y · 월 m · d)이 있는 서식에만 건다. 시각(hh:mm · mm:ss)과 기간([h]:mm)은
    날짜 체계와 관계없는 숫자라 그대로 옮긴다 — 예전엔 1462일이 더해져 저장 검증이 저장 전체를 막거나
    (1904 → 1900), 옮길 수 없는 날짜로 보고 글자 '12:00:00' · '1 day, 6:30:00' 으로 썼다(1900 → 1904,
    검수 보완 3회차 F3). 덮어쓰기와 새 행 모두."""
    from openpyxl.utils.datetime import CALENDAR_MAC_1904
    when = datetime.datetime(2026, 12, 21, 13, 45)
    noon, dur, sec = datetime.time(12, 0), datetime.timedelta(days=1, hours=6, minutes=30), \
        datetime.time(0, 0, 30)
    fmts = {"t": "hh:mm", "d": "[h]:mm", "s": "mm:ss", "w": "yyyy-mm-dd hh:mm",
            "nt": "hh:mm", "nd": "[h]:mm"}

    def book(path, rows, is_1904):
        wb = openpyxl.Workbook()
        if is_1904:
            wb.epoch = CALENDAR_MAC_1904
        ws = wb.active
        ws.title = "Data"
        ws.append(["ID", "V"])
        for k, v in rows:
            ws.append([k, v])
            if not isinstance(v, str):
                ws.cell(ws.max_row, 2).number_format = fmts[k]
        wb.save(str(path))
        return str(path)

    a = book(tmp_path / "a.xlsx", [("t", noon), ("d", dur), ("s", sec), ("w", when),
                                   ("nt", noon), ("nd", dur)], src_1904)
    b = book(tmp_path / "b.xlsx", [("t", "old"), ("d", "old"), ("s", "old"), ("w", "old")],
             not src_1904)
    _two_way_save(a, b)
    wb = openpyxl.load_workbook(b)
    ws = wb["Data"]
    rows = {ws.cell(r, 1).value: ws.cell(r, 2) for r in range(2, ws.max_row + 1)}
    for k in ("t", "d", "s", "w", "nt", "nd"):
        assert rows[k].data_type in ("n", "d"), (k, rows[k].value, rows[k].data_type)
    assert rows["t"].value == noon and rows["nt"].value == noon
    assert rows["s"].value == sec
    assert rows["d"].value == dur and rows["nd"].value == dur
    assert rows["w"].value == when
