# -*- coding: utf-8 -*-
"""v239 — CSV · JSON · uasset 에서 바뀐 값이 조용히 빠지지 않는다.

1) 글자 인코딩 추정과 손상된 바이트   2) JSON 의 표 밖 항목
3) 내용을 풀지 못한 uasset            4) DataTable 의 배열 · struct 배열 · 맵 · 셋
"""
import json
import struct

import pytest

from excelmerge import folder_compare as FC
from excelmerge import loaders as L
from excelmerge import uasset_parser as P
from excelmerge.diff_engine import compute_diff, match_columns

from test_uasset_soft_path import _DT, _fstr


@pytest.fixture(autouse=True)
def _fresh():
    L.clear_values_cache()
    FC._pair_equal_cache.clear()


def _page(monkeypatch, codec):
    """PC 의 ANSI 코드 페이지를 정한다(None = Windows 가 아님)."""
    monkeypatch.setattr(L, "_ansi_code_page", lambda: codec and (codec, codec.upper()))


def _w(path, data):
    path.write_bytes(data if isinstance(data, bytes) else data.encode("utf-8"))
    return str(path)


def _changed(a, b):
    m, _meta = compute_diff(a, b, 0, 0, match_columns(a, b, 0))
    return [(row[0][1] or row[0][2], m[0][c][1] or m[0][c][2], x[1], x[2])
            for row in m for c, x in enumerate(row) if x[0] != "same"]


# ── 1. 글자 인코딩 ────────────────────────────────────────────────────────────

@pytest.mark.parametrize("enc,rows_a,rows_b", [
    ("cp1252", ["Café Crème", "Größe", "Peña"], ["Cafè Crême", "Grüße", "Peña"]),
    ("shift_jis", ["東京タワー", "大阪城", "赤い"], ["東京ダワー", "大坂城", "青い"]),
    ("gbk", ["北京市", "上海东", "红龙"], ["北京布", "上海西", "绿龙"]),
])
@pytest.mark.parametrize("page", [None, "cp949", "cp1252", "own"])
def test_ansi_csv_never_hides_an_edit(tmp_path, monkeypatch, enc, rows_a, rows_b, page):
    """어느 PC 에서 열어도 바뀐 값은 다르게 보인다. 그 인코딩을 쓰는 PC 면 글자도 맞다."""
    _page(monkeypatch, enc if page == "own" else page)
    text = lambda rows: "id,name\n" + "".join(f"{i},{r}\n" for i, r in enumerate(rows, 1))
    a = _w(tmp_path / "a.csv", text(rows_a).encode(enc))
    b = _w(tmp_path / "b.csv", text(rows_b).encode(enc))
    ma, mb = L.load_csv_as_matrix(a), L.load_csv_as_matrix(b)
    assert "\ufffd" not in str(ma) + str(mb)
    for x, y, mx, my in zip(rows_a, rows_b, ma[1:], mb[1:]):
        assert (mx[1] != my[1]) or x == y
    assert not FC.content_equal(a, b)
    if page == "own":
        assert [r[1] for r in ma[1:]] == rows_a
        assert L.text_decode_note(a) == f"a.csv 인코딩: {enc.upper()}(추정)"


def test_korean_cp949_file_reads_the_same_everywhere_and_equals_its_utf8_copy(tmp_path, monkeypatch):
    for page in (None, "cp949"):
        _page(monkeypatch, page)
        L.clear_values_cache()
        for ext, d in ((".csv", ","), (".tsv", "\t")):
            text = f"ID{d}이름\n1{d}가나다\n2{d}한글 표\n"
            a, b = _w(tmp_path / f"a{ext}", text.encode("cp949")), _w(tmp_path / f"b{ext}", text)
            assert L.load_values_any(a) == [["ID", "이름"], ["1", "가나다"], ["2", "한글 표"]]
            assert L.text_decode_note(a) == f"a{ext} 인코딩: CP949(추정)"
            L.load_values_any(b)
            assert L.text_decode_note(b) == ""
            assert FC.content_equal(a, b)


def test_every_byte_survives_the_last_resort_decode(tmp_path, monkeypatch):
    """cp1252 에 없는 다섯 바이트(81 8D 8F 90 9D)까지 256바이트가 모두 다른 글자다."""
    _page(monkeypatch, None)
    raw = bytes(b for b in range(256) if b not in b"\r\n\x00")
    text = L._decode_text_bytes(raw, str(tmp_path / "x.csv"))
    assert len(set(text)) == len(raw) and "\ufffd" not in text
    assert L._decode_text_bytes("€ “é”".encode("cp1252")) == "€ “é”"


@pytest.mark.parametrize("page", [None, "cp949", "cp1252"])
def test_a_few_damaged_bytes_keep_the_file_utf8(tmp_path, monkeypatch, page):
    """UTF-8 파일의 한 바이트가 깨졌다고 전체가 다른 인코딩으로 읽히지 않는다. 깨진 값은 보이고 구분된다."""
    _page(monkeypatch, page)
    text = "id,name\n1,가나다라\n2,Größe ♥\n3,끝\n"
    raw = text.encode("utf-8")
    at = raw.index("나".encode()) + 1
    paths = [_w(tmp_path / f"{x:02x}.csv", raw[:at] + bytes([x]) + raw[at + 1:]) for x in (0xFF, 0xFE)]
    ma, mb = (L.load_csv_as_matrix(p) for p in paths)
    assert ma[2:] == [["2", "Größe ♥"], ["3", "끝"]]
    assert "\\xff" in ma[1][1] and ma[1][1].startswith("가") and ma[1][1].endswith("다라")
    assert "\\xfe" in mb[1][1] and ma[1][1] != mb[1][1]
    assert "\ufffd" not in str(ma)
    assert "손상된 바이트" in L.text_decode_note(paths[0])
    assert not FC.content_equal(*paths)


def test_damage_is_not_confused_with_the_same_text_written_out(tmp_path, monkeypatch):
    _page(monkeypatch, None)
    good = "id,v\n1,가나다라마바사\n2,"
    a = _w(tmp_path / "a.csv", good.encode() + b"\xff\n")
    b = _w(tmp_path / "b.csv", good + "\\xff\n")
    assert L.load_values_any(a) == L.load_values_any(b)
    assert not FC.content_equal(a, b)
    # 손상까지 같고 줄바꿈만 다른 파일은 같다
    c = _w(tmp_path / "c.csv", (good.encode() + b"\xff\n").replace(b"\n", b"\r\n"))
    assert FC.content_equal(a, c)


@pytest.mark.parametrize("no_orjson", [False, True])
def test_damaged_and_ansi_json_still_load(tmp_path, monkeypatch, no_orjson):
    _page(monkeypatch, "cp1252")
    if no_orjson:
        monkeypatch.setattr(L, "_get_orjson", lambda: None)
    rec = json.dumps([{"id": 1, "t": "가나다라"}], ensure_ascii=False).encode()
    p = tmp_path / "t.json"
    _w(p, rec.replace("다".encode(), b"\xeb\x8b"))
    m = L.load_json_as_matrix(str(p))
    assert m[1] == ["1", "가나\\xeb\\x8b라"]
    assert L.text_decode_note(str(p))
    _w(p, '[{"id": 1, "t": "Größe"}]'.encode("cp1252"))
    assert L.load_json_as_matrix(str(p))[1] == ["1", "Größe"]
    assert L.text_decode_note(str(p)) == "t.json 인코딩: CP1252(추정)"
    _w(p, '[{"id": 1, "t": "Größe"}]')          # 고친 파일에는 안내가 남지 않는다
    assert L.load_json_as_matrix(str(p))[1] == ["1", "Größe"]
    assert L.text_decode_note(str(p)) == ""


# ── 2. JSON 의 표 밖 항목 ─────────────────────────────────────────────────────

def _json(path, obj):
    return _w(path, json.dumps(obj, ensure_ascii=False))


def _pair(a, b):
    return L.align_json_tables((a, b), (L.load_values_any(a), L.load_values_any(b)))


def test_plain_and_single_key_json_are_unchanged(tmp_path):
    rows = [{"id": 1, "p": 10}, {"id": 2, "q": None}]
    want = [["id", "p", "q"], ["1", "10", ""], ["2", "", ""]]
    assert L.load_json_as_matrix(_json(tmp_path / "a.json", rows)) == want
    assert L.load_json_as_matrix(_json(tmp_path / "b.json", {"K": rows})) == want
    assert L.load_json_as_matrix(_json(tmp_path / "c.json", {"a": {"b": [1, 2]}})) == [
        ["path", "value"], ["a.b[0]", "1"], ["a.b[1]", "2"]]


def test_metadata_next_to_the_table_stays_tabular_and_is_compared(tmp_path):
    rows = [{"id": i, "p": i * 10} for i in range(1, 4)]
    a = _json(tmp_path / "a.json", {"version": 1, "rows": rows})
    b = _json(tmp_path / "b.json", {"version": 2, "rows": [{"id": 9, "p": 0}] + rows})
    ma, mb = _pair(a, b)
    assert ma[0] == ["id", "p", L.JSON_EXTRA_COL] and ma[1] == ["1", "10", ""]
    assert ma[-1] == ["$.version", "", "1"] and ma.extra_rows == 1
    got = _changed(ma, mb)
    assert ("$.version", L.JSON_EXTRA_COL, "1", "2") in got
    assert {g[0] for g in got} == {"9", "$.version"}      # 앞에 끼운 레코드 때문에 번지지 않는다


def test_every_section_takes_part(tmp_path):
    doc = lambda v, hp, rate: {"version": v, "items": [{"id": 1, "p": 10}, {"id": 2, "p": 5}],
                               "monsters": [{"id": 1, "hp": hp}], "settings": {"rate": rate, "tags": []}}
    (tmp_path / "a").mkdir(); (tmp_path / "b").mkdir()
    a = _json(tmp_path / "a" / "config.json", doc(1, 100, 0.5))
    b = _json(tmp_path / "b" / "config.json", doc(2, 999, 0.9))
    assert [g[0] for g in _changed(*_pair(a, b))] == ["$.version", "$.monsters[0]", "$.settings.rate"]
    assert not FC.content_equal(a, b)
    c = _w(tmp_path / "b" / "same.json", json.dumps(doc(1, 100, 0.5), indent=4))
    assert FC.content_equal(a, c)                          # 들여쓰기만 다른 재저장


def test_both_files_use_the_same_section(tmp_path):
    """레코드 수가 뒤바뀌어도, 한쪽이 비어 있어도 같은 항목끼리 비교한다."""
    recs = lambda n, k: [{"id": i, k: i} for i in range(n)]
    a = _json(tmp_path / "a.json", {"items": recs(3, "p"), "mobs": recs(2, "hp")})
    b = _json(tmp_path / "b.json", {"items": recs(3, "p"), "mobs": recs(4, "hp")})
    ma, mb = _pair(a, b)
    assert ma.section == mb.section
    assert len(_changed(ma, mb)) == 4                     # 새 mobs 2개 × 2열
    a = _json(tmp_path / "c.json", {"added": [], "items": recs(1, "p")})
    b = _json(tmp_path / "d.json", {"added": recs(5, "x"), "items": recs(1, "p")})
    ma, mb = _pair(a, b)
    assert ma.section == mb.section == "items"
    assert all(g[0].startswith("$.added") for g in _changed(ma, mb))
    a = _json(tmp_path / "e.json", {"rev": 1, "rows": []})
    b = _json(tmp_path / "f.json", {"rev": 1, "rows": recs(2, "x")})
    for pair in ((a, b), (b, a)):
        ma, mb = _pair(*pair)
        assert ma[0] == mb[0] == ["id", "x", L.JSON_EXTRA_COL]
        assert {g[0] for g in _changed(ma, mb)} == {"0", "1"}


def test_a_renamed_table_key_is_reported(tmp_path):
    rows = [{"id": 1}]
    a, b, c = (_json(tmp_path / f"{n}.json", d) for n, d in
               (("a", {"Old": rows}), ("b", {"New": rows}), ("c", rows)))
    ma, mb = _pair(a, b)
    assert ma == mb and L.json_section_note(ma, mb) == "표 항목 이름이 다름: A Old, B New"
    assert L.json_section_note(ma, ma) == "" == L.json_section_note(ma, [["id"]])
    assert not FC.content_equal(a, b) and not FC.content_equal(a, c)


def test_records_without_fields_do_not_break_the_layout(tmp_path):
    m = L.load_json_as_matrix(_json(tmp_path / "a.json", {"v": 1, "rows": [{}]}))
    assert len({len(r) for r in (m[0], m[-1])}) == 1 and m[-1] == ["$.v", "1"]


def _wait(cond, secs=15):
    import time
    from PyQt5.QtWidgets import QApplication
    end = time.time() + secs
    while time.time() < end and not cond():
        QApplication.processEvents()
        time.sleep(0.01)
    assert cond()


def test_json_metadata_is_not_merged_into_excel(qapp, tmp_path, monkeypatch):
    """JSON → 엑셀 병합에서 표 밖의 항목은 준비되지 않는다. 레코드는 그대로 병합된다."""
    import openpyxl
    from excelmerge import diff_view as dv
    from excelmerge.main_window import MainWindow
    told = []
    monkeypatch.setattr(dv.QMessageBox, "information", lambda *a, **k: told.append(a[2]))
    a = _json(tmp_path / "a.json", {"version": 3, "rows": [{"id": 1, "p": 7}, {"id": 2, "p": 8}]})
    wb = openpyxl.Workbook()
    wb.active.append(["id", "p"]); wb.active.append([1, 5])
    b = str(tmp_path / "b.xlsx"); wb.save(b)
    win = MainWindow()
    v = win.open_file_compare(a, b)
    v._run_compare()
    _wait(lambda: "비교 완료" in win.status.currentMessage())
    row = next(r for r, x in enumerate(v._diff_matrix) if x[0][1] == "$.version")
    cells = {(r, c) for r, x in enumerate(v._diff_matrix) for c in range(len(x))}
    monkeypatch.setattr(v.panel_a.table, "get_selected_cells", lambda: {(row, 0), (row, 2)})
    monkeypatch.setattr(v.panel_b.table, "get_selected_cells", set)
    v._stage_selected("a_to_b")
    assert not v._staged and "병합할 수 없습니다" in told[-1]
    monkeypatch.setattr(v.panel_a.table, "get_selected_cells", lambda: cells)
    v._stage_selected("a_to_b")
    assert v._staged and all(r != row for r, _c in v._staged)
    assert "JSON 표에 속하지 않는 셀 3개 제외됨" in win.status.currentMessage()     # 경로 · 값 · 열 머리글
    v._staged.clear()
    win.close()


def _xlsx(path, rows):
    import openpyxl
    wb = openpyxl.Workbook()
    for r in rows:
        wb.active.append(r)
    wb.save(str(path))
    return str(path)


def _open(a, b):
    from excelmerge.main_window import MainWindow
    win = MainWindow()
    v = win.open_file_compare(a, b)
    v._run_compare()
    _wait(lambda: "비교 완료" in win.status.currentMessage())
    return win, v


def _seen(v):
    """화면에서 바뀐 칸 {(행의 글자, A 값, B 값)} — 키가 어느 열이든 경로로 찾는다."""
    return {("|".join(x[1] or x[2] for x in row[:-1]), row[-1][1], row[-1][2])
            for row in v._diff_matrix[1:] if row[-1][0] != "same"}


def test_metadata_is_compared_whatever_the_key_column_is(qapp, tmp_path):
    """키를 다른 열로 바꾸거나 두 파일의 열 순서가 달라도 표 밖의 항목이 '키 빈 행' 으로 빠지지 않는다."""
    doc = lambda v: {"version": v, "orders": [{"sku": f"S{i}", "ref": f"R{i}"} for i in range(3)]}
    win, v = _open(_json(tmp_path / "a.json", doc(1)), _json(tmp_path / "b.json", doc(2)))
    v._on_key_col_changed(1)
    _wait(lambda: win.status.currentMessage().startswith("키:"))
    assert _seen(v) == {("|$.version", "1", "2")}
    assert "제외됨" not in win.status.currentMessage()
    v._on_key_col_changed(0)
    _wait(lambda: "1행 A열" in win.status.currentMessage())
    assert _seen(v) == {("$.version|", "1", "2")}
    win.close()
    win, v = _open(_json(tmp_path / "c.json", {"v": 1, "rows": [{"id": 1, "name": "x"}]}),
                   _json(tmp_path / "d.json", {"v": 2, "rows": [{"name": "x", "id": 1}]}))
    assert _seen(v) == {("$.v|", "1", "2")} and "변경된 셀: 1개" in win.status.currentMessage()
    win.close()


def test_a_remembered_key_beyond_the_records_falls_back_to_the_first_column(qapp, tmp_path):
    """기억한 키 열 번호가 '(표 밖의 값)' 열에 걸리면 모든 레코드가 빠진다 — A열로 되돌린다."""
    from excelmerge import prefs
    a = _json(tmp_path / "a.json", {"v": 1, "rows": [{"id": 1, "n": 2}, {"id": 2, "n": 3}]})
    b = _json(tmp_path / "b.json", {"v": 1, "rows": [{"id": 1, "n": 2}, {"id": 2, "n": 9}]})
    prefs.save_sheet_key2(a, None, 0, 2, "gone")
    win, v = _open(a, b)
    assert v._key_col == 0 and "변경된 셀: 1개" in win.status.currentMessage()
    win.close()


def test_paths_that_differ_only_in_case_are_all_compared(tmp_path):
    """행의 키는 대소문자를 가리지 않는다 — 겹친 경로의 둘째 값이 빠지면 안 된다."""
    doc = lambda x: {"Rev": 1, "rev": x, "a.b": 1, "a": {"b": x}, "rows": [{"p": 1}]}
    got = _changed(*_pair(_json(tmp_path / "a.json", doc(2)), _json(tmp_path / "b.json", doc(3))))
    assert [g[0] for g in got] == ["$.rev (2)", "$.a.b (2)"]


def test_the_section_that_matches_the_workbook_is_the_table(tmp_path):
    """레코드가 더 많은 다른 항목(로그)이 있어도 상대 엑셀과 열이 맞는 항목을 표로 쓴다."""
    doc = {"items": [{"id": 1, "price": 11}, {"id": 2, "price": 20}],
           "log": [{"ts": i, "msg": "m"} for i in range(9)]}
    a = _json(tmp_path / "a.json", doc)
    assert L.load_values_any(a).section == "log"
    b = _xlsx(tmp_path / "b.xlsx", [["Price list"], ["id", "price"], [1, 10], [2, 20]])
    for paths in ((a, b), (b, a)):
        got = L.align_json_tables(paths, [L.load_values_any(p) for p in paths])
        assert got[paths.index(a)].section == "items"
    # 열이 하나도 맞지 않으면 레코드가 가장 많은 항목 그대로
    c = _xlsx(tmp_path / "c.xlsx", [["x"], [1]])
    assert L.align_json_tables((a, c), [L.load_values_any(p) for p in (a, c)])[0].section == "log"


def test_three_json_files_use_the_same_section(tmp_path):
    recs = lambda n, k: [{"id": i, k: i} for i in range(n)]
    paths = [_json(tmp_path / f"{i}.json", {"items": recs(3, "p"), "mobs": recs(n, "hp")})
             for i, n in enumerate((2, 5, 2))]
    got = L.align_json_tables(paths, [L.load_values_any(p) for p in paths])
    assert len({t.section for t in got}) == 1


def test_the_extra_column_header_is_never_written_to_a_workbook(qapp, tmp_path, monkeypatch):
    """머리글에 빈 셀이 있어 열을 자리로 맞춘 비교에서도 '(표 밖의 값)' 열은 저장되지 않는다."""
    import openpyxl
    from excelmerge import diff_view as dv
    monkeypatch.setattr(dv.QMessageBox, "information", lambda *a, **k: None)
    a = _json(tmp_path / "a.json", {"rev": 3, "rows": [{"sku": "S1", "": 2, "price": 3},
                                                       {"sku": "S2", "": 4, "price": 5}]})
    b = _xlsx(tmp_path / "b.xlsx", [["sku", None, "price", "note"], ["S1", 2, 9, "keep"], ["OLD", 1, 1, "x"]])
    win, v = _open(a, b)
    old = next(r for r, x in enumerate(v._diff_matrix) if x[0][2] == "OLD")
    assert not v._json_extra_cells({(old, 3)}, "a_to_b")          # 행 삭제는 막지 않는다
    cells = {(r, c) for r, x in enumerate(v._diff_matrix) for c in range(len(x))}
    monkeypatch.setattr(v.panel_a.table, "get_selected_cells", lambda: cells)
    monkeypatch.setattr(v.panel_b.table, "get_selected_cells", set)
    v._stage_selected("a_to_b")
    v._save_staged("b")
    _wait(lambda: "저장 후 다시 비교함" in win.status.currentMessage())
    got = [list(r) for r in openpyxl.load_workbook(b).active.iter_rows(values_only=True)]
    assert got == [["sku", None, "price", "note"], ["S1", 2, 3, "keep"], ["S2", 4, 5, None]]
    win.close()


def test_huge_integers_and_nan_in_json_are_read_as_written(tmp_path):
    """64비트를 넘는 정수는 실수로 바뀌어 뒷자리 변경이 사라졌고, NaN 이 있는 파일은 열리지 않았다."""
    a = _w(tmp_path / "a.json", '[{"tx": 123456789012345678901234567890, "v": NaN}]')
    b = _w(tmp_path / "b.json", '[{"tx": 123456789012345678901234567899, "v": -Infinity}]')
    assert L.load_values_any(a)[1] == ["123456789012345678901234567890", "NaN"]
    assert L.load_values_any(b)[1] == ["123456789012345678901234567899", "-Infinity"]
    assert not FC.content_equal(a, b)


# ── 3 · 4. uasset ─────────────────────────────────────────────────────────────

class _DT4(_DT):
    """배열 · struct · 맵 · 셋과 임포트 · 익스포트 테이블까지 짜는 합성 DT."""

    def __init__(self, extra_names=(), tables=False):
        super().__init__(extra_names=extra_names)
        self.imports: list[tuple[int, str]] = []
        self.tables = tables

    def arr(self, name, inner, items, body=None, count=None):
        body = b"".join(items) if body is None else body
        n = len(items) if count is None else count
        return self._tag(name, "ArrayProperty", struct.pack("<i", n) + body, extra=self.fname(inner))

    def struct_(self, name, sname, value):
        return self._tag(name, "StructProperty", value, extra=self.fname(sname) + b"\0" * 16)

    def structs(self, name, sname, items):
        return self.arr(name, "StructProperty", items,
                        body=self.struct_(name, sname, b"".join(items)))

    def props(self, *tags):
        return b"".join(tags) + self.fname("None")

    def map_(self, name, k, v, pairs, removed=()):
        body = struct.pack("<i", len(removed)) + b"".join(removed) + struct.pack("<i", len(pairs))
        return self._tag(name, "MapProperty", body + b"".join(x + y for x, y in pairs),
                         extra=self.fname(k) + self.fname(v))

    def set_(self, name, inner, items):
        return self._tag(name, "SetProperty", struct.pack("<ii", 0, len(items)) + b"".join(items),
                         extra=self.fname(inner))

    def str_(self, name, s):
        return self._tag(name, "StrProperty", _fstr(s))

    def asset(self, pkg, name) -> int:
        """임포트 두 개(패키지 · 에셋)를 더하고 참조 번호를 돌려준다."""
        self.imports += [(0, pkg), (-len(self.imports) - 1, name)]
        return -len(self.imports)

    def build(self) -> bytes:
        if not self.tables:
            return super().build()
        head_props = self.props(self.int_("RowStructRef", 1)) + struct.pack("<i", 0)
        body = head_props + struct.pack("<i", len(self.rows))
        for key, tags in self.rows:
            body += self.fname(key) + b"".join(tags) + self.fname("None")
        for f in ("/Script/CoreUObject", "Class", "None"):
            self.n(f)
        imp = b"".join(self.fname("/Script/CoreUObject") + self.fname("Class") + struct.pack("<i", o)
                       + self.fname(n) + self.fname("None") + struct.pack("<i", 0)
                       for o, n in self.imports)
        name_tbl = b"".join(_fstr(s) + b"\0\0\0\0" for s in self.names)

        def head(total, name_off):
            h = struct.pack("<Iiiiii", P._UASSET_MAGIC, -8, 864, 522, self.ue5, 0)
            h += struct.pack("<ii", 0, total) + _fstr("None")
            h += struct.pack("<iiiii", 0, len(self.names), name_off, 0, 0) + _fstr("LocId")
            i_off = name_off + len(name_tbl)
            e_off = i_off + len(imp)
            return h + struct.pack("<7i", 0, 0, 1, e_off, len(self.imports), i_off, e_off + 96) + b"\0" * 32

        off = len(head(0, 0))
        total = off + len(name_tbl) + len(imp) + 96
        exp = struct.pack("<iiii", -1, 0, 0, 0) + b"\0" * 12 + struct.pack("<qq", len(body), total)
        return head(total, off) + name_tbl + imp + exp.ljust(96, b"\0") + body + b"\xc1\x83\x2a\x9e"


def _i(v):
    return struct.pack("<i", v)


def _cell(tmp_path, dt, col, name="t.uasset"):
    m = P.load_uasset_as_matrix(dt.save(tmp_path, name))
    assert m[0][0] == "RowName", m[:4]
    return m[1][m[0].index(col)]


def _loot(weights=(1, 2, 3, 4, 5, 6), items=(100, 200), price=50, extra=(), tables=False, name="Item"):
    dt = _DT4(extra_names=extra, tables=tables)
    dt.row("Row_1",
           dt.arr("Weights", "IntProperty", [_i(w) for w in weights]),
           dt.structs("Loot", "LootEntry", [
               dt.props(dt._tag("Kind", "NameProperty", dt.fname(name)), dt.int_("Id", i)) for i in items]),
           dt.map_("Prices", "NameProperty", "IntProperty", [(dt.fname(name), _i(price))]),
           dt.set_("Tags", "NameProperty", [dt.fname(name)]),
           dt.int_("Hp", 7))
    return dt


@pytest.mark.parametrize("tables", [False, True])
def test_arrays_maps_and_struct_arrays_show_every_change(tmp_path, tables):
    base = P.load_uasset_as_matrix(_loot(tables=tables).save(tmp_path, "a.uasset"))
    assert base[0] == ["RowName", "Weights", "Loot", "Prices", "Tags", "Hp"]
    assert base[1][1].startswith("[1, 2, 3, 4, 5, … #") and base[1][2].startswith("[2 structs #")
    assert base[1][3].startswith("map(count=1 #") and base[1][4:] == ["[Item]", "7"]
    for col, kw in (("Weights", dict(weights=(1, 2, 3, 4, 5, 999))), ("Loot", dict(items=(100, 777))),
                    ("Prices", dict(price=9999))):
        m = P.load_uasset_as_matrix(_loot(tables=tables, **kw).save(tmp_path, "b.uasset"))
        assert [g[1] for g in _changed(base, m)] == [col]
        assert not FC.content_equal(str(tmp_path / "a.uasset"), str(tmp_path / "b.uasset"))


def test_name_numbers_and_name_case_do_not_fake_a_change(tmp_path):
    """이름 테이블의 순서와 FName 의 대소문자는 저장할 때마다 달라질 수 있다."""
    a = P.load_uasset_as_matrix(_loot().save(tmp_path, "a.uasset"))
    b = P.load_uasset_as_matrix(_loot(extra=("Zed", "Other")).save(tmp_path, "b.uasset"))
    assert a == b
    c = P.load_uasset_as_matrix(_loot(name="ITEM").save(tmp_path, "c.uasset"))
    assert a[1][2:4] == c[1][2:4]

    def struct_set(name):
        dt = _DT4()
        dt.row("R", dt.set_("S", "StructProperty", [
            dt.props(dt._tag("Kind", "NameProperty", dt.fname(name)))]), dt.int_("Id", 1))
        return _cell(tmp_path, dt, "S")
    assert struct_set("Item") == struct_set("ITEM") != struct_set("Other")


def test_short_arrays_keep_their_plain_text(tmp_path):
    dt = _DT4()
    dt.row("R", dt.arr("I", "IntProperty", [_i(1), _i(2)]), dt.arr("E", "IntProperty", []),
           dt.arr("En", "EnumProperty", [dt.fname("EKind::Fire")]),
           dt.arr("B", "ByteProperty", [b"\x01", b"\x02"]),
           dt.arr("S", "StrProperty", [_fstr("a"), _fstr("b")]), dt.structs("N", "X", []),
           dt.map_("M", "IntProperty", "IntProperty", []))
    m = P.load_uasset_as_matrix(dt.save(tmp_path))
    assert m[1][1:] == ["[1, 2]", "[]", "[EKind::Fire]", "[1, 2]", "[a, b]", "[0 structs]", "map(count=0)"]


def test_string_arrays_that_would_print_alike_are_told_apart(tmp_path):
    seen = set()
    for items in (["a, b"], ["a", "b"], [], [""], ["", ""]):
        dt = _DT4()
        dt.row("R", dt.arr("S", "StrProperty", [_fstr(s) for s in items]), dt.int_("Id", 1))
        seen.add(_cell(tmp_path, dt, "S"))
    assert len(seen) == 5


def test_undecodable_values_depend_on_their_bytes(tmp_path):
    """풀지 못하는 원소 · struct · 긴 값은 바이트로 만든 표지가 붙는다."""
    def make(x):
        dt = _DT4()
        dt.row("R", dt.arr("Odd", "MulticastDelegateProperty", [bytes([9] * 20 + [x])]),
               dt.struct_("Native", "FrameRange", b"\x07" * 11 + bytes([x])),
               dt.structs("Natives", "FrameRange", [b"\x07" * 11 + bytes([x])] * 2),
               dt.map_("M", "IntProperty", "StructProperty", [(_i(1), b"\x07" * 11 + bytes([x]))]),
               dt.int_("Id", 1))
        return P.load_uasset_as_matrix(dt.save(tmp_path, f"{x}.uasset"))
    a, b = make(1), make(2)
    assert [g[1] for g in _changed(a, b)] == ["Odd", "Native", "Natives", "M"]
    assert a == make(1)


def test_static_array_members_get_their_own_column(tmp_path):
    dt = _DT4()
    second = bytearray(dt.int_("Cost", 20)); struct.pack_into("<i", second, 20, 1)
    dt.row("R", dt.int_("Cost", 10), bytes(second))
    m = P.load_uasset_as_matrix(dt.save(tmp_path))
    assert m == [["RowName", "Cost", "Cost[1]"], ["R", "10", "20"]]


def test_object_references_are_shown_as_paths_not_numbers(tmp_path):
    """참조 번호는 저장할 때마다 달라진다 — 같은 번호의 다른 에셋은 다르고, 다른 번호의 같은 에셋은 같다."""
    def make(first, icon):
        dt = _DT4(tables=True)
        if first:
            dt.asset("/Game/Zoo/Lion", "Lion")
        i = dt.asset(f"/Game/Icons/{icon}", icon)
        dt.row("R", dt._tag("Icon", "ObjectProperty", _i(i)), dt._tag("None_", "ObjectProperty", _i(0)))
        return P.load_uasset_as_matrix(dt.save(tmp_path))[1]
    assert make(False, "Sword") == make(True, "Sword") == ["R", "Obj(/Game/Icons/Sword.Sword)", "Obj(0)"]
    assert make(False, "Sword") != make(False, "Shield")


def test_a_table_whose_first_row_name_has_a_big_number_is_read_in_full(tmp_path):
    """첫 행 이름의 번호가 크거나 첫 열이 bool 이면 시작점을 놓쳐 표 한가운데를 행 하나로 읽었다."""
    dt = _DT4(tables=True)
    for i in range(3):
        flag = dt.fname("On") + dt.fname("BoolProperty") + struct.pack("<ii", 0, 0) + b"\1\0"
        dt.rows.append((f"Mob{i}", [flag, dt.int_("Hp", i)])); dt.n(f"Mob{i}")
    orig = dt.fname
    dt.fname = lambda s: struct.pack("<ii", dt.n(s), 900_001) if s.startswith("Mob") else orig(s)
    m = P.load_uasset_as_matrix(dt.save(tmp_path))
    assert m == [["RowName", "On", "Hp"]] + [[f"Mob{i}_900000", "true", str(i)] for i in range(3)]


@pytest.mark.parametrize("tables", [False, True])
def test_rows_after_a_broken_one_do_not_hide_changes(tmp_path, tables):
    def make(last):
        dt = _DT4(tables=tables)
        for i in range(4):
            dt.row(f"R{i}", dt.int_("Hp", i))
        dt.rows[2][1].append(dt._tag("Odd", "FieldPathProperty", b"\1\2"))    # 파서가 모르는 타입
        dt.row("R9", dt.int_("Hp", last))
        return P.load_uasset_as_matrix(dt.save(tmp_path))
    a, b = make(1), make(2)
    assert a[0] == ["RowName", "Hp", P.UNREAD_COL] and a[1] == ["R0", "0", ""]
    assert a[-1][0] == P.UNREAD_ROW and a[-1][2].startswith("3행 #")
    assert [g[0] for g in _changed(a, b)] == [P.UNREAD_ROW]


def test_an_asset_that_is_not_a_table_differs_when_its_bytes_differ(tmp_path):
    def make(fill):
        raw = _DT4().build()[:-4] + bytes([fill]) * 400
        return _w(tmp_path / f"{fill}.uasset", raw)
    a, b = make(0x11), make(0x63)
    ma, mb = P.load_uasset_as_matrix(a), P.load_uasset_as_matrix(b)
    assert ma[0] == ["field", "value"] and "표시할 수 없습니다" in ma[1][1]
    assert [g[0] for g in _changed(ma, mb)] == ["content_sha1"]
    assert not FC.content_equal(a, b)
