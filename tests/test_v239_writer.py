# -*- coding: utf-8 -*-
"""v239 저장 — 서식만 있는 열을 지우지 않는다(office-1), 날짜 · 참거짓을 글자로 저장하지 않는다(office-2).

.xls · .xlsb 는 이 파일이 최소 구조로 직접 만든다(쓰는 라이브러리를 의존성에 더하지 않으려고).
"""
import datetime as dt
import json
import struct
import zipfile

import openpyxl
import pytest
from openpyxl.styles import Border, Font, PatternFill, Side

from excelmerge import workers, xlsx_writer as xw
from excelmerge.constants import DIR_A2B, STATUS_SAME
from excelmerge.diff3_engine import SRC_LEFT, compute_diff3
from excelmerge.diff3_workers import write_merge3
from excelmerge.diff_engine import compute_diff
from excelmerge.loaders import _cell_to_str, clear_values_cache, load_values_any
from excelmerge.value_types import LooseTyper, _date_serial, _parse_shown
from native_s1_support import need_native

RED = PatternFill("solid", fgColor="FFFF0000")
THIN = Side(style="thin")
BOX = Border(THIN, THIN, THIN, THIN)


# ── 만들기 · 저장하기 ─────────────────────────────────────────────────────────

def _xlsx(path, rows, edit=None, sheet="S"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    for r in rows:
        ws.append(r)
    if edit:
        edit(wb, ws)
    wb.save(str(path))
    return str(path)


def _csv(path, text):
    path.write_text(text, encoding="utf-8")
    return str(path)


class D:
    """날짜 서식(번호 fmt)의 숫자 칸."""
    def __init__(self, serial, fmt=14):
        self.serial, self.fmt = float(serial), fmt


def _formats(rows):
    return [0] + sorted({v.fmt for r in rows for v in r if isinstance(v, D)})


def _xls(path, rows, sheet="S", d1904=False):
    def rec(t, b=b""):
        return struct.pack("<HH", t, len(b)) + b

    def bof(t):
        return rec(0x809, struct.pack("<HHHHII", 0x600, t, 0x0DBB, 0x07CC, 0, 6))
    fmts = _formats(rows)
    head = (bof(5) + rec(0x42, struct.pack("<H", 1200)) + rec(0x22, struct.pack("<H", d1904))
            + b"".join(rec(0xE0, struct.pack("<HHH", 0, f, 0) + bytes(14)) for f in fmts))
    name = sheet.encode("latin1")
    bound = lambda off: rec(0x85, struct.pack("<IBB", off, 0, 0) + bytes([len(name), 0]) + name)
    body = bof(0x10) + rec(0x200, struct.pack("<IIHHH", 0, len(rows), 0, max(map(len, rows)), 0))
    for r, row in enumerate(rows):
        for c, v in enumerate(row):
            if v is None:
                continue
            if isinstance(v, bool):
                body += rec(0x205, struct.pack("<HHHBB", r, c, 0, v, 0))
            elif isinstance(v, D):
                body += rec(0x203, struct.pack("<HHHd", r, c, fmts.index(v.fmt), v.serial))
            elif isinstance(v, (int, float)):
                body += rec(0x203, struct.pack("<HHHd", r, c, 0, v))
            else:
                body += rec(0x204, struct.pack("<HHHHB", r, c, 0, len(v), 1) + v.encode("utf-16le"))
    stream = head + bound(len(head) + len(bound(0)) + 4) + rec(0xA) + body + rec(0xA)
    stream = stream.ljust(4096, b"\0")
    stream += bytes(-len(stream) % 512)
    n, end, free = len(stream) // 512, 0xFFFFFFFE, 0xFFFFFFFF
    fat = [0xFFFFFFFD, end] + [i + 3 for i in range(n)]
    fat[-1] = end
    fat += [free] * (128 - len(fat))
    hdr = (bytes.fromhex("D0CF11E0A1B11AE1") + bytes(16) + struct.pack("<HHHHH", 0x3E, 3, 0xFFFE, 9, 6)
           + bytes(6) + struct.pack("<IIIIIIIII", 0, 1, 1, 0, 4096, end, 0, end, 0)
           + struct.pack("<I", 0) + struct.pack("<I", free) * 108)

    def entry(nm, t, child, start, size):
        u = (nm + "\0").encode("utf-16le") if nm else b""
        return (u.ljust(64, b"\0") + struct.pack("<HBBIII", len(u), t, 1, free, free, child) + bytes(36)
                + struct.pack("<IQ", start, size))
    path.write_bytes(hdr + struct.pack("<128I", *fat) + entry("Root Entry", 5, 1, end, 0)
                     + entry("Workbook", 2, free, 2, len(stream)) + entry("", 0, free, 0, 0) * 2 + stream)
    return str(path)


def _xlsb(path, rows, sheet="S"):
    def var(n):
        out = b""
        while True:
            n, low = n >> 7, n & 0x7F
            out += bytes([low | (0x80 if n else 0)])
            if not n:
                return out

    def rec(t, b=b""):
        return (bytes([t]) if t < 128 else bytes([t & 0x7F | 0x80, t >> 7])) + var(len(b)) + b

    def text(s):
        return struct.pack("<I", len(s)) + s.encode("utf-16le")
    fmts = _formats(rows)
    styles = (rec(617, struct.pack("<I", len(fmts)))
              + b"".join(rec(47, struct.pack("<HH", 0, f) + bytes(12)) for f in fmts) + rec(618))
    book = (rec(153, struct.pack("<II", 0, 0) + text("")) + rec(143)
            + rec(156, struct.pack("<II", 0, 1) + text("rId1") + text(sheet)) + rec(144) + rec(157, bytes(26)))
    data = rec(148, struct.pack("<IIII", 0, len(rows) - 1, 0, max(map(len, rows)) - 1)) + rec(145)
    for r, row in enumerate(rows):
        data += rec(0, struct.pack("<I", r) + bytes(21))
        for c, v in enumerate(row):
            if v is None:
                continue
            at = lambda s=0: struct.pack("<II", c, s)
            if isinstance(v, bool):
                data += rec(4, at() + bytes([v]))
            elif isinstance(v, D):
                data += rec(5, at(fmts.index(v.fmt)) + struct.pack("<d", v.serial))
            elif isinstance(v, (int, float)):
                data += rec(5, at() + struct.pack("<d", v))
            else:
                data += rec(6, at() + text(v))
    data += rec(146)
    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("[Content_Types].xml",
                   '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
        z.writestr("xl/_rels/workbook.bin.rels",
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   f'<Relationship Id="rId1" Type="{rel}/worksheet" Target="worksheets/sheet1.bin"/>'
                   f'<Relationship Id="rId2" Type="{rel}/styles" Target="styles.bin"/></Relationships>')
        z.writestr("xl/workbook.bin", book)
        z.writestr("xl/styles.bin", styles)
        z.writestr("xl/worksheets/sheet1.bin", data)
    return str(path)


def _diff(src, dst):
    clear_values_cache()
    return compute_diff(load_values_any(src), load_values_any(dst), key_col=0, key_row=0)


def _changed(src, dst):
    return [(r, c) for r, row in enumerate(_diff(src, dst)[0]) for c, x in enumerate(row) if x[0] != STATUS_SAME]


def _merge(src, dst, cells=None):
    """화면의 A→B 저장과 같은 길. cells 를 안 주면 달라진 칸 모두."""
    m, meta = _diff(src, dst)
    staged = {(r, c): DIR_A2B for r, row in enumerate(m) for c, x in enumerate(row)
              if x[0] != STATUS_SAME and (cells is None or (r, c) in cells)}
    assert staged, "준비한 칸이 없다"
    w = workers.StagedMergeWorker(None, dst, m, meta, staged, "S", src, "S")
    done, err = [], []
    w.done.connect(done.append)
    w.error.connect(err.append)
    w.run()
    assert not err and done, err
    clear_values_cache()


def _merge3(tmp_path, left, base, cells=None):
    vals = [load_values_any(p) for p in (left, base, base)]
    m, meta = compute_diff3(*vals, 0, 0, None)
    want = {(r, c): SRC_LEFT for r, row in enumerate(m) for c, x in enumerate(row)
            if x[1] != x[2] and (cells is None or (r, c) in cells)}
    out = str(tmp_path / "result.xlsx")
    info = {}
    write_merge3(base, out, [("S", m, meta, None, want)], {SRC_LEFT: left}, info=info)
    clear_values_cache()
    return out, info["counts"]


def _ws(path):
    return openpyxl.load_workbook(path)["S"]


def _part(path, name="xl/worksheets/sheet1.xml"):
    with zipfile.ZipFile(path) as z:
        return z.read(name).decode("utf-8")


# ── office-1: 원래 값이 없던 열의 서식 ────────────────────────────────────────

GANTT = ("C2", "D2", "D3", "E3")


def _plan(path, owner):
    def edit(wb, ws):
        for ref in GANTT:
            ws[ref].fill = RED
        ws["G1"].border = ws["G2"].border = BOX
        ws.merge_cells("A5:B5")
        ws["A5"] = "Notes"
        ws["B5"].border = BOX
        ws.column_dimensions["D"].width = 3
        for r in range(7, 10):           # 값 없는 행의 서식
            ws.cell(r, 1).border = BOX
    return _xlsx(path, [["Task", "Owner"], ["Design", "Ann"], ["Build", owner]], edit)


def _assert_plan_formats(path):
    ws = _ws(path)
    assert all(ws[ref].fill.fgColor.rgb == "FFFF0000" for ref in GANTT)
    assert ws["G1"].border.left.style == ws["G2"].border.left.style == "thin"
    assert all(ws.cell(r, 1).border.left.style == "thin" for r in range(7, 10))
    assert "A5:B5" in {str(x) for x in ws.merged_cells.ranges} and ws.column_dimensions["D"].width == 3


@pytest.mark.parametrize("mode", ["", "0", "1"])
def test_merging_one_cell_keeps_format_only_columns(tmp_path, monkeypatch, mode):
    if mode == "1":
        need_native()
    monkeypatch.setenv("EXCELMERGE_NATIVE", mode)
    a, b = _plan(tmp_path / "a.xlsx", "Bob"), _plan(tmp_path / "b.xlsx", "Carl")
    before = _part(b)
    _merge(a, b)
    _assert_plan_formats(b)
    assert _ws(b)["B3"].value == "Bob" and not _changed(a, b)
    assert before.count("<c ") == _part(b).count("<c ")
    assert 'ref="A1:G9"' in _part(b)


def test_three_file_save_keeps_format_only_columns(tmp_path):
    a, b = _plan(tmp_path / "a.xlsx", "Bob"), _plan(tmp_path / "b.xlsx", "Carl")
    out, counts = _merge3(tmp_path, a, b)
    _assert_plan_formats(out)
    assert _ws(out)["B3"].value == "Bob" and counts["del_cols"] == 0


def test_adding_and_deleting_rows_keeps_format_only_columns(tmp_path):
    fill = lambda wb, ws: [setattr(ws.cell(r, 4), "fill", RED) for r in range(1, 5)]
    a = _xlsx(tmp_path / "a.xlsx", [["ID", "Name"], ["k1", "x"], ["k3", "z"], ["k4", "w"]])
    b = _xlsx(tmp_path / "b.xlsx", [["ID", "Name"], ["k1", "x"], ["k2", "y"], ["k3", "z"]], fill)
    _merge(a, b)
    ws = _ws(b)
    assert [ws.cell(r, 1).value for r in range(1, 5)] == ["ID", "k1", "k3", "k4"]
    assert [ws.cell(r, 4).fill.fgColor.rgb for r in range(1, 4)] == ["FFFF0000"] * 3


@pytest.mark.parametrize("mode", ["", "0", "1"])
def test_only_columns_emptied_by_the_merge_are_reported(tmp_path, monkeypatch, mode):
    """이번 병합이 비운 열만 고른다 — 네이티브와 파이썬이 같다."""
    if mode == "1":
        need_native()
    monkeypatch.setenv("EXCELMERGE_NATIVE", mode)

    def edit(wb, ws):
        ws["C1"].fill = ws["C2"].fill = RED
        ws["D2"].fill, ws["D3"] = RED, "last"
    p = _xlsx(tmp_path / "t.xlsx", [["ID", "Old"], ["k1", "v"], ["k2", None]], edit)
    call = lambda patches, dels: xw._promote_empty_cols_to_delete(patches, dels, p, "S", promote_rows=False)[2]
    assert call({"A2": "z"}, set()) == set()
    assert call({"C2": "", "F9": ""}, set()) == set()              # 원래 비어 있던 칸을 비우는 것
    assert call({"B1": "", "B2": ""}, set()) == {"B"}
    assert call({"A2": "z"}, {3}) == {"D"}                         # 값이 지우는 행에만 있던 열


def test_a_table_with_a_spare_format_only_column_beside_it(tmp_path):
    from openpyxl.worksheet.table import Table

    def edit(wb, ws):
        ws.add_table(Table(displayName="Stock", ref="A1:B3"))
        ws["D1"].fill = ws["D2"].fill = RED
    a = _xlsx(tmp_path / "a.xlsx", [["Item", "Qty"], ["Pen", 1], ["Ink", 9]], edit)
    b = _xlsx(tmp_path / "b.xlsx", [["Item", "Qty"], ["Pen", 1], ["Ink", 2]], edit)
    _merge(a, b)
    ws = _ws(b)
    assert ws["B3"].value == 9 and ws["D2"].fill.fgColor.rgb == "FFFF0000" and ws.tables["Stock"].ref == "A1:B3"


# ── office-2: .xls · .xlsb 의 날짜 · 참거짓 ───────────────────────────────────

HEAD = ["Item", "Due", "Done", "At", "Start", "Span", "Code", "Qty"]
OLD_ROWS = [HEAD,
            ["Pen", D(46096), True, D(46096.4375, 22), D(0.4375, 21), D(1.0625, 46), "007", 3],
            ["Ink", D(46101), False, D(46101.5, 22), D(0.75, 21), D(0.5, 46), "10", 1.25],
            ["Cap", D(46105), True, D(46105.25, 22), D(0.25, 21), D(2.5, 46), "1E5", 7]]
WANT = {"Pen": [dt.datetime(2026, 3, 15), True, dt.datetime(2026, 3, 15, 10, 30), dt.time(10, 30),
                dt.timedelta(days=1, hours=1, minutes=30), "007", 3],
        "Cap": [dt.datetime(2026, 3, 24), True, dt.datetime(2026, 3, 24, 6), dt.time(6),
                dt.timedelta(days=2, hours=12), "1E5", 7]}


def _target(path, plain=False, d1904=False, item="Pen"):
    """Ink 행은 원본과 같다. plain 이면 날짜 서식이 없는 칸들(글자)이다."""
    def edit(wb, ws):
        if d1904:
            wb.epoch = openpyxl.utils.datetime.CALENDAR_MAC_1904
        ws["B2"].font = Font(bold=True)
        ws["B2"].fill = RED
        ws["J2"] = "=B2-DATE(2026,1,1)"
    if plain:
        old = [item, "tbd", "no", "-", "-", "-", 7, "many"]
    else:
        old = [item, dt.date(2026, 3, 10), False, dt.datetime(2026, 3, 10, 9), dt.time(9), dt.timedelta(hours=30),
               7, 1]
    ink = ["Ink", dt.date(2026, 3, 20), False, dt.datetime(2026, 3, 20, 12), dt.time(18), dt.timedelta(hours=12),
           "10", 1.25]
    return _xlsx(path, [HEAD, old, ink], edit)


def _row(path, item):
    ws = _ws(path)
    return next([c.value for c in r[1:8]] for r in ws.iter_rows(max_col=8) if r[0].value == item)


@pytest.mark.parametrize("make,ext", [(_xls, "xls"), (_xlsb, "xlsb")])
@pytest.mark.parametrize("plain", [False, True])
@pytest.mark.parametrize("d1904", [False, True])
def test_typed_cells_from_older_excel_formats(tmp_path, make, ext, plain, d1904):
    src = make(tmp_path / ("old." + ext), OLD_ROWS)
    dst = _target(tmp_path / "new.xlsx", plain, d1904)
    _merge(src, dst)
    assert _row(dst, "Pen") == WANT["Pen"] and _row(dst, "Cap") == WANT["Cap"]
    # J 열(수식)은 원본에 없는 열이라 다르게 남는다
    assert [c for c in _changed(src, dst) if c[1] < 8] == []
    b2 = _ws(dst)["B2"]
    assert b2.font.b and b2.fill.fgColor.rgb == "FFFF0000" and b2.is_date     # 나머지 서식은 그대로


def test_source_with_the_1904_date_system(tmp_path):
    src = _xls(tmp_path / "old.xls", [["Item", "Due"], ["Pen", D(46096 - 1462)]], d1904=True)
    dst = _xlsx(tmp_path / "new.xlsx", [["Item", "Due"], ["Pen", dt.date(2026, 3, 10)]])
    _merge(src, dst)
    assert _ws(dst)["B2"].value == dt.datetime(2026, 3, 15) and not _changed(src, dst)


def test_a_new_row_follows_the_date_format_of_its_column(tmp_path):
    def edit(wb, ws):
        ws["B2"].number_format = "dd/mm/yyyy"
        ws["A3"].border = ws["B3"].border = BOX             # 붙일 자리에 이미 있는 서식
    src = _xls(tmp_path / "old.xls", [["Item", "Due"], ["Pen", D(46096)], ["Cap", D(46105)]])
    dst = _xlsx(tmp_path / "new.xlsx", [["Item", "Due"], ["Pen", dt.date(2026, 3, 15)]], edit)
    _merge(src, dst)
    cell = _ws(dst)["B3"]
    assert (cell.value, cell.number_format, cell.border.left.style) == (dt.datetime(2026, 3, 24), "dd/mm/yyyy", "thin")


def test_a_number_into_a_date_cell_does_not_become_a_date(tmp_path):
    """날짜 서식이 남으면 5 가 1900-01-05 로 읽혀 저장 검증이 저장 전체를 막았다."""
    dst = _xlsx(tmp_path / "x.xlsx", [["Item", "Due"], ["Pen", dt.date(2026, 3, 10)]])
    dst2 = _xlsx(tmp_path / "c.xlsx", [["Item", "Due"], ["Pen", dt.date(2026, 3, 10)]])
    for src, to in ((_xls(tmp_path / "old.xls", [["Item", "Due"], ["Pen", 5]]), dst),
                    (_csv(tmp_path / "s.csv", "Item,Due\nPen,5\n"), dst2)):
        _merge(src, to)
        assert _ws(to)["B2"].value == 5 and not _changed(src, to)


def test_table_header_from_xls_stays_text(tmp_path):
    from openpyxl.worksheet.table import Table
    add = lambda wb, ws: ws.add_table(Table(displayName="T1", ref="A1:B2"))
    src = _xls(tmp_path / "old.xls", [["Item", 2026], ["Pen", 1]])
    dst = _xlsx(tmp_path / "new.xlsx", [["Item", "Year"], ["Pen", 1]], add)
    _merge(src, dst)
    assert _ws(dst)["B1"].value == "2026" and _ws(dst).tables["T1"].tableColumns[1].name == "2026"


# ── office-2: CSV · JSON 은 받는 칸 · 그 열의 종류로 ──────────────────────────

CSV = ("Item,Due,Done,Note,Zip\n"
       "Pen,2026-03-15,true,2026-01-01,00501\n"
       "Ink,2026-03-20,false,true,10001\n"
       "Cap,2026-03-24,true,2026-02-02,10002\n")


def _csv_target(path, d1904=False):
    def edit(wb, ws):
        if d1904:
            wb.epoch = openpyxl.utils.datetime.CALENDAR_MAC_1904
        ws["B2"].number_format = ws["B3"].number_format = "yyyy/mm/dd"
        ws["G1"], ws["G2"] = "Days", "=B2-DATE(2026,1,1)"
    return _xlsx(path, [["Item", "Due", "Done", "Note", "Zip"],
                        ["Pen", dt.date(2026, 3, 10), False, "memo", "00100"],
                        ["Ink", dt.date(2026, 3, 20), False, "x", "10001"]], edit)


def _json(path):
    rows = [ln.split(",") for ln in CSV.splitlines()]
    path.write_text(json.dumps([dict(zip(rows[0], r)) for r in rows[1:]]), encoding="utf-8")
    return str(path)


@pytest.mark.parametrize("kind", ["csv", "json"])
@pytest.mark.parametrize("d1904", [False, True])
def test_untyped_text_takes_the_type_of_the_target_cell(tmp_path, kind, d1904):
    src = _csv(tmp_path / "s.csv", CSV) if kind == "csv" else _json(tmp_path / "s.json")
    dst = _csv_target(tmp_path / "t.xlsx", d1904)
    _merge(src, dst)
    ws = _ws(dst)
    assert [c.value for c in ws[2][:5]] == ["Pen", dt.datetime(2026, 3, 15), True, "2026-01-01", "00501"]
    assert [c.value for c in ws[4][:5]][:4] == ["Cap", dt.datetime(2026, 3, 24), True, "2026-02-02"]   # 새 행
    assert ws["D3"].value == "true"                          # 글자 칸의 true 는 글자다
    assert ws["B2"].number_format == ws["B4"].number_format == "yyyy/mm/dd"
    assert [c for c in _changed(src, dst) if c[1] < 5] == []


@pytest.mark.parametrize("text", ["15/03/2026", "2026-3-15", "2026-02-30", "2026-03-15T10:00", "TRUE", "soon",
                                  "2026-03-15 00:00:00", "10:30:00", "0999-01-01"])
def test_text_that_is_not_the_displayed_form_stays_text(tmp_path, text):
    src = _csv(tmp_path / "s.csv", f"Item,Due\nPen,{text}\n")
    dst = _xlsx(tmp_path / "t.xlsx", [["Item", "Due"], ["Pen", dt.date(2026, 3, 10)]])
    _merge(src, dst)
    assert _ws(dst)["B2"].value == text and not _changed(src, dst)


def test_an_empty_target_cell_uses_the_nearest_cells_of_its_column(tmp_path):
    src = _csv(tmp_path / "s.csv", "Item,Due,Memo\nPen,2026-03-15,2026-03-15\nInk,2026-03-20,ok\n")
    dst = _xlsx(tmp_path / "t.xlsx", [["Item", "Due", "Memo"], ["Pen", None, None],
                                      ["Ink", dt.date(2026, 3, 20), "ok"]])
    _merge(src, dst)
    assert [c.value for c in _ws(dst)[2]] == ["Pen", dt.datetime(2026, 3, 15), "2026-03-15"]


def test_three_file_save_types_a_csv_side(tmp_path):
    left, base = _csv(tmp_path / "s.csv", CSV), _csv_target(tmp_path / "t.xlsx")
    out, _counts = _merge3(tmp_path, left, base, {(1, 1), (1, 2)} | {(3, c) for c in range(5)})
    ws = _ws(out)
    assert [ws["B2"].value, ws["C2"].value, ws["B4"].value, ws["C4"].value] == [
        dt.datetime(2026, 3, 15), True, dt.datetime(2026, 3, 24), True]


def test_xlsx_to_xlsx_does_not_use_the_typer(tmp_path, monkeypatch):
    from excelmerge import value_types
    monkeypatch.setattr(value_types, "LooseTyper", None)
    a = _xlsx(tmp_path / "a.xlsx", [["Item", "Due"], ["Pen", "2026-03-15"]])
    b = _xlsx(tmp_path / "b.xlsx", [["Item", "Due"], ["Pen", dt.date(2026, 3, 10)]])
    _merge(a, b)
    assert _ws(b)["B2"].value == "2026-03-15"                # 소스가 글자면 글자


# ── 일련번호 계산은 로더와 같은 글자로 되돌아온다 ─────────────────────────────

@pytest.mark.parametrize("d1904", [False, True])
def test_serials_read_back_as_the_same_text(d1904):
    import random
    from excelmerge.value_types import _shown_values
    rng = random.Random(3)
    base = dt.datetime(1904, 1, 2)
    vals = [base + dt.timedelta(milliseconds=rng.randrange(0, 60_000 * 86_400_000)) for _ in range(1500)]
    vals += [v.date() for v in vals[:300]] + [v.time() for v in vals[:300]]
    vals += [v - base for v in vals[300:600]] + [dt.date(9999, 12, 31), dt.datetime(2026, 3, 16)]
    if not d1904:
        vals += [dt.date(1900, 1, 1), dt.date(1900, 2, 28), dt.date(1900, 3, 1), dt.date(1901, 1, 1)]
    styles = (b'<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cellXfs>'
              b'<xf numFmtId="22"/><xf numFmtId="46"/></cellXfs></styleSheet>')
    cells = [(_date_serial(v, d1904), int(isinstance(v, dt.timedelta))) for v in vals]
    assert [_cell_to_str(x) for x in _shown_values(styles, d1904, cells)] == [str(v) for v in vals]


def test_dates_outside_the_date_system_are_kept_as_text():
    assert _date_serial(dt.date(1899, 12, 31), False) is None
    assert _date_serial(dt.date(1903, 12, 31), True) is None
    typer = LooseTyper(({}, []), None, True)                # 표 서식이 없는 통합문서
    assert typer._decide("1903-12-31", dt.date(1903, 12, 31), None, "A", 1) == (("s", None), None)
    assert set(_parse_shown("10:30:00")) == {"time", "span"} and set(_parse_shown("1 day, 2:00:00")) == {"span"}


# ── 열의 종류를 찾을 때 낱말과 오류값은 건너뛴다 ──────────────────────────────

def test_words_in_a_date_column_do_not_hide_its_type(tmp_path):
    """'TBD' · 'Total' · 오류값이 끝에 있거나 받는 칸에 있어도 날짜 열은 날짜 열이다."""
    def edit(wb, ws):
        ws["B5"].value, ws["B5"].data_type = "#N/A", "e"
    src = _csv(tmp_path / "s.csv", "Load,ETA,Signed,Memo\nL1,2026-01-02,true,ok\nL2,2026-01-05,false,2026-01-05\n"
                                   "L3,2026-01-06,true,true\nTotal,,,\nL4,2026-01-07,false,2026-01-07\n")
    dst = _xlsx(tmp_path / "t.xlsx", [["Load", "ETA", "Signed", "Memo"], ["L1", dt.date(2026, 1, 2), True, "ok"],
                                      ["L2", "TBD", "?", "late"], ["L3", None, None, None],
                                      ["Total", "n/a", "2 of 3", "end"]], edit)
    _merge(src, dst, {(r, c) for r in range(1, 9) for c in range(4) if r != 4})
    got = {r[0]: r[1:] for r in _ws(dst).iter_rows(min_row=2, values_only=True)}
    assert got["L2"] == (dt.datetime(2026, 1, 5), False, "2026-01-05")
    assert got["L3"] == (dt.datetime(2026, 1, 6), True, "true")
    assert got["L4"] == (dt.datetime(2026, 1, 7), False, "2026-01-07")      # 글자 열은 글자다


def test_dates_stored_as_text_and_text_format_cells_stay_text(tmp_path):
    def edit(wb, ws):
        ws["C2"].number_format = "@"                         # 비어 있지만 '텍스트' 로 정해 둔 칸
    src = _csv(tmp_path / "s.csv", "Id,Day,Code\na,2026-05-01,2026-05-01\nb,2026-05-02,2026-05-02\nc,2026-05-03,x\n")
    dst = _xlsx(tmp_path / "t.xlsx", [["Id", "Day", "Code"], ["a", dt.date(2026, 5, 1), None],
                                      ["b", "2026-05-02", dt.date(2026, 5, 2)]], edit)
    _merge(src, dst)
    ws = _ws(dst)
    assert ws["C2"].value == "2026-05-01" and ws["C2"].number_format == "@"
    assert ws["B4"].value == "2026-05-03"                    # 가장 가까운 값이 글자로 적은 날짜다


# ── 결과가 비어 보이는 수식 열 ────────────────────────────────────────────────

@pytest.mark.parametrize("mode", ["", "0", "1"])
def test_deleting_the_first_row_of_a_filled_down_formula_keeps_the_column(tmp_path, monkeypatch, mode):
    """채워 내린(공유) 수식은 첫 칸에만 원문이 있다. 결과가 모두 빈 글자일 때 첫 행을 지우면 남은 칸을 빈 칸으로
    보고 열의 수식을 모두 지웠다."""
    if mode == "1":
        need_native()
    monkeypatch.setenv("EXCELMERGE_NATIVE", mode)
    a = _xlsx(tmp_path / "a.xlsx", [["Order", "State"], ["O2", "ok"], ["O3", "ok"]])
    b = _xlsx(tmp_path / "b.xlsx", [["Order", "State"], ["O1", "ok"], ["O2", "ok"], ["O3", "ok"]])
    xml = _part(b)
    for r in (2, 3, 4):
        f = ('<f t="shared" ref="C2:C4" si="0">IF(B2="late","!","")</f>' if r == 2 else '<f t="shared" si="0"/>')
        at = xml.index("</row>", xml.index(f'r="B{r}"'))
        xml = xml[:at] + f'<c r="C{r}" t="str">{f}<v></v></c>' + xml[at:]
    with zipfile.ZipFile(b) as z:
        parts = [(i, z.read(i.filename)) for i in z.infolist()]
    with zipfile.ZipFile(b, "w") as z:
        for i, data in parts:
            z.writestr(i, xml.encode() if i.filename.endswith("sheet1.xml") else data)
    _merge(a, b)
    ws = _ws(b)
    assert [ws.cell(r, 1).value for r in range(1, 4)] == ["Order", "O2", "O3"]
    assert ws["C2"].value == '=IF(B2="late","!","")' and str(ws["C3"].value).startswith("=")
