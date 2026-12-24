# -*- coding: utf-8 -*-
"""v240 — 값 외 차이(value_notes · vba)의 핵심. 합성 데이터만 쓴다.

값이 같은 셀의 수식 · 값 종류, 행과 시트의 순서, 매크로 코드가 다르면 예전에는 아무 안내가 없었다. 여기서는 찾는 규칙과
거짓 알림이 없는지를 보고, 화면은 다른 시험이 본다.
"""
import json
import random
import re
import struct
import time
import zipfile

import pytest

from excelmerge import cell_scan, loaders, vba
from excelmerge import value_notes as vn
from excelmerge.constants import KIND_BOOL, KIND_DATE, KIND_ERROR, KIND_NULL, KIND_NUMBER, KIND_TEXT
from excelmerge.diff3_engine import compute_diff3
from excelmerge.diff_engine import compute_diff, match_columns, usable_col_meta

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


@pytest.fixture(autouse=True)
def fresh():
    loaders.clear_values_cache()
    yield
    loaders.clear_values_cache()


# ── 합성 통합문서 ─────────────────────────────────────────────────────────────

class F:
    """수식 셀 — 본문, 저장된 결과, <f> 의 속성."""
    def __init__(self, body, value, attrs=""):
        self.body, self.value, self.attrs = body, value, attrs


class E(str):
    """오류 셀."""


def _esc(text):
    return str(text).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _ref(r, c):
    return chr(65 + c) + str(r + 1)


def _cell(r, c, v):
    at = 'r="%s"' % _ref(r, c)
    if isinstance(v, F):
        kind = ' t="str"' if isinstance(v.value, str) else ""
        value = "" if v.value is None else "<v>%s</v>" % _esc(v.value)
        body = "<f%s>%s</f>" % (v.attrs, _esc(v.body)) if v.body else "<f%s/>" % v.attrs
        return "<c %s%s>%s%s</c>" % (at, kind, body, value)
    if isinstance(v, E):
        return '<c %s t="e"><v>%s</v></c>' % (at, v)
    if isinstance(v, bool):
        return '<c %s t="b"><v>%d</v></c>' % (at, v)
    if isinstance(v, str):
        return '<c %s t="inlineStr"><is><t>%s</t></is></c>' % (at, _esc(v))
    return "<c %s><v>%s</v></c>" % (at, v)


def _sheet(rows):
    body = "".join('<row r="%d">%s</row>' % (r + 1, "".join(_cell(r, c, v) for c, v in enumerate(row) if v is not None))
                   for r, row in enumerate(rows))
    return '<?xml version="1.0" encoding="UTF-8"?>\n<worksheet xmlns="%s"><sheetData>%s</sheetData></worksheet>' % (MAIN, body)


def _book(path, sheets, macro=None):
    """sheets = {이름: 행 목록 | 시트 XML}."""
    names = list(sheets)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                   '<Default Extension="xml" ContentType="application/xml"/></Types>')
        z.writestr("xl/workbook.xml", '<workbook xmlns="%s" xmlns:r="%s"><sheets>%s</sheets></workbook>' % (
            MAIN, REL, "".join('<sheet name="%s" sheetId="%d" r:id="r%d"/>' % (_esc(n), i, i) for i, n in enumerate(names, 1))))
        z.writestr("xl/_rels/workbook.xml.rels",
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">%s</Relationships>'
                   % "".join('<Relationship Id="r%d" Type="%s/worksheet" Target="worksheets/sheet%d.xml"/>' % (i, REL, i)
                             for i in range(1, len(names) + 1)))
        for i, n in enumerate(names, 1):
            z.writestr("xl/worksheets/sheet%d.xml" % i, sheets[n] if isinstance(sheets[n], str) else _sheet(sheets[n]))
        if macro is not None:
            z.writestr("xl/vbaProject.bin", macro)
    return str(path)


def _compare(paths, sheet=None, key_col=0, **kw):
    """화면과 같은 순서로 비교한 뒤 값 외 차이를 찾는다."""
    tables = [loaders.load_values_any(p, None, sheet) for p in paths]
    if len(paths) == 3:
        cols = None
        matrix, rows = compute_diff3(*tables, key_col, 0, cols)
        return vn.compare_cells(paths, sheet, tables, matrix, rows, cols, ref=1, **kw), matrix, rows
    cols = usable_col_meta(match_columns(*tables), key_col) if key_col >= 0 else None
    matrix, rows = compute_diff(*tables, key_col, 0, cols)
    return vn.compare_cells(paths, sheet, tables, matrix, rows, cols, **kw), matrix, rows


def _pair(tmp_path, a, b, sheet=None, key_col=0, **kw):
    a, b = ({"Orders": x} if isinstance(x, (list, str)) else x for x in (a, b))
    return _compare([_book(tmp_path / "a.xlsx", a), _book(tmp_path / "b.xlsx", b)], sheet, key_col, **kw)[0]


# ── 수식 비교 규칙 ────────────────────────────────────────────────────────────

ROW_ADDED = [(r, r) for r in range(5)] + [(None, 5)] + [(r, r + 1) for r in range(5, 12)]     # 6행에 한 행 추가
COL_ADDED = [(0, 0), (1, 1), (None, 2)] + [(c, c + 1) for c in range(2, 8)]                    # C열 추가
SAME_LINES = [(i, i) for i in range(20)]

RULES = [   # 이름, A, B, A 자리, B 자리, 행 짝, 열 짝, 같은가
    ("값만 우연히 같음", "B2*2", "B2+2", (1, 2), (1, 2), None, None, False),
    ("행 밀림 상대", "B7*2", "B8*2", (6, 2), (7, 2), ROW_ADDED, None, True),
    ("행 밀림 절대", "$B$10*B7", "$B$11*B8", (6, 2), (7, 2), ROW_ADDED, None, True),
    ("절대가 다른 행으로", "$B$10*B7", "$B$12*B8", (6, 2), (7, 2), ROW_ADDED, None, False),
    ("범위가 늘어남", "SUM(B2:B10)", "SUM(B2:B11)", (11, 1), (12, 1), ROW_ADDED, None, True),
    ("범위가 그대로", "SUM(B2:B10)", "SUM(B2:B10)", (11, 1), (12, 1), ROW_ADDED, None, True),
    ("범위가 줄어듦", "SUM(B2:B10)", "SUM(B2:B9)", (11, 1), (12, 1), ROW_ADDED, None, False),
    ("더한 행까지 넣은 범위", "SUM(B2:B5)", "SUM(B2:B6)", (11, 1), (12, 1), ROW_ADDED, None, True),
    ("더한 행에서 시작하는 범위", "SUM(B6:B9)", "SUM(B6:B10)", (11, 1), (12, 1), ROW_ADDED, None, True),
    ("표 아래로 넉넉한 범위가 밀림", "SUM(B2:B900)", "SUM(B2:B901)", (11, 1), (12, 1), ROW_ADDED, None, True),
    ("표 아래로 넉넉한 범위를 고침", "SUM(B2:B900)", "SUM(B2:B1900)", (11, 1), (12, 1), ROW_ADDED, None, False),
    ("열 밀림 상대", "D2*2", "E2*2", (1, 4), (1, 5), None, COL_ADDED, True),
    ("열 밀림 절대", "$D$2*2", "$E$2*2", (1, 4), (1, 5), None, COL_ADDED, True),
    ("열 전체", "SUM(D:D)", "SUM(E:E)", (1, 7), (1, 8), None, COL_ADDED, True),
    ("행 전체", "SUM($8:$8)", "SUM($9:$9)", (1, 7), (1, 7), ROW_ADDED, None, True),
    ("다른 열로", "D2*2", "F2*2", (1, 4), (1, 5), None, COL_ADDED, False),
    ("바뀐 시트의 범위", "VLOOKUP(A2,Rates!$A$2:$D$10,4,0)", "VLOOKUP(A2,Rates!$A$2:$D$20,4,0)", (1, 3), (1, 3), None, None, True),
    ("그대로인 시트의 범위", "SUM(Fixed!$A$2:$A$10)", "SUM(Fixed!$A$2:$A$20)", (1, 3), (1, 3), None, None, False),
    ("이 시트를 이름으로 적음", "SUM(Own!$B$2:$B$10)", "SUM(Own!$B$2:$B$9)", (1, 3), (1, 3), None, None, False),
    ("다른 시트로", "Rates!B2", "Rates2!B2", (1, 3), (1, 3), None, None, False),
    ("$ 를 붙임", "B2*2", "$B$2*2", (1, 2), (1, 2), None, None, False),
    ("대소문자 · 시트 이름의 따옴표", "sum('Rates'!A1)&\"é\"", "SUM(Rates!A1)&\"é\"", (1, 2), (1, 2), None, None, True),
    ("다른 시트의 이름 정의", "'Rates'!Tax*2", "Rates!Tax*2", (1, 2), (1, 2), None, None, True),
    ("문자열 속 좌표", 'IF(B2,"B5","x")', 'IF(B3,"B6","x")', (1, 2), (2, 2), None, None, False),
    ("문자열의 대소문자", 'IF(B2,"a","x")', 'IF(B2,"A","x")', (1, 2), (1, 2), None, None, False),
    ("함수 이름의 숫자", "LOG10(B5)", "LOG10(B6)", (4, 2), (5, 2), None, None, True),
    ("표 참조", "SUM(T1[Q5])", "SUM(T1[Q6])", (4, 2), (5, 2), None, None, False),
    ("표 참조의 특수 글자", "SUM(T1[a'[b])+B5", "SUM(T1[a'[b])+B6", (4, 2), (5, 2), None, None, True),
    ("그대로인 시트를 한 행 아래로", "Fixed!B7*2", "Fixed!B8*2", (6, 2), (7, 2), ROW_ADDED, None, False),
    ("그대로인 시트의 같은 자리", "Fixed!B7*2", "Fixed!B7*2", (6, 2), (7, 2), ROW_ADDED, None, True),
    ("바뀐 시트를 한 행 아래로", "Rates!B7*2", "Rates!B8*2", (6, 2), (7, 2), ROW_ADDED, None, True),
    ("상대 행 전체", "COUNTA(7:7)", "COUNTA(8:8)", (6, 2), (7, 2), ROW_ADDED, None, True),
    ("상대 행 전체가 다른 행으로", "COUNTA(7:7)", "COUNTA(2:2)", (6, 2), (6, 2), None, None, False),
    ("좌표를 닮은 시트 이름", "Q1!$B$3*2", "Q2!$B$3*2", (3, 2), (4, 2), ROW_ADDED, None, False),
    ("배열 수식과 보통 수식", cell_scan.ARRAY + "SUM(A1:A2*2)", "SUM(A1:A2*2)", (3, 2), (3, 2), None, None, False),
    ("외부 통합문서의 번호", "[1]Rates!B5", "[2]Rates!B5", (4, 2), (4, 2), None, None, True),
    ("외부 통합문서의 행", "[1]Fixed!$B$5", "[1]Fixed!$B$9", (4, 2), (4, 2), None, None, True),
    ("행 번호와 같은 상수", "B5*5", "B6*6", (4, 2), (5, 2), None, None, False),
    ("지수", "B5*1E5", "B6*1E6", (4, 2), (5, 2), None, None, False),
    ("깨진 참조", "B5*2", "#REF!*2", (4, 2), (4, 2), None, None, False),
    # 다른 프로그램이 다시 저장하면서 바꾸는 표기
    ("_xlfn.", "_xlfn.CONCAT(B5,C5)", "CONCAT(B5,C5)", (4, 3), (4, 3), None, None, True),
    ("_xlws.", "_xlfn._xlws.FILTER(B2:B9,C2:C9)", "_xlfn.FILTER(B2:B9,C2:C9)", (4, 3), (4, 3), None, None, True),
    ("TRUE()", "IF(TRUE,B5,FALSE)", "IF(TRUE(),B5,FALSE())", (4, 3), (4, 3), None, None, True),
    ("쉼표 뒤 공백", "SUM(B5,C5)", "SUM(B5, C5)", (4, 3), (4, 3), None, None, True),
    ("쉼표 뒤 줄바꿈", "SUM(B5,C5)", "SUM(B5,\r\n  C5)", (4, 3), (4, 3), None, None, True),
    ("문자열 속 쉼표 뒤 공백", 'B5&", "', 'B5&","', (4, 3), (4, 3), None, None, False),
    ("공백은 교차 연산자", "SUM(B2:C9 C2:D9)", "SUM(B2:C9,C2:D9)", (4, 4), (4, 4), None, None, False),
    ("다른 함수", "_xlfn.CONCAT(B5,C5)", "CONCATENATE(B5,C5)", (4, 3), (4, 3), None, None, False),
]


def _same(rows=None, cols=None):
    return vn.SameFormula(vn._line_map(rows or SAME_LINES, 0, 1), vn._line_map(cols or SAME_LINES, 0, 1),
                          lambda prefix: prefix == vn.sheet_prefix("Fixed"), vn.sheet_prefix("Own"))


@pytest.mark.parametrize("name, a, b, at_a, at_b, rows, cols, want", RULES, ids=[r[0] for r in RULES])
def test_formula_rules(name, a, b, at_a, at_b, rows, cols, want):
    assert _same(rows, cols)((a, 0, 0), (b, 0, 0), at_a, at_b) is want
    back = [[(j, i) for i, j in m] if m else None for m in (rows, cols)]
    assert _same(*back)((b, 0, 0), (a, 0, 0), at_b, at_a) is want, "순서를 바꿔도 같은 답"


def test_shared_formula_against_plain():
    same = _same()
    assert same(("B2*2", 5, 0), ("B7*2", 0, 0), (6, 2), (6, 2))
    assert same(("B2*2", 0, 1), ("C2*2", 0, 0), (1, 3), (1, 3))
    assert not same(("B2*2", 5, 0), ("B7*3", 0, 0), (6, 2), (6, 2))
    assert same(("", 0, 0), ("B7*3", 0, 0), (6, 2), (6, 2)), "본문을 모르는 수식은 다르다고 하지 않는다"


def test_remembered_answers_do_not_change_results():
    """한 열을 채운 수식은 한 번만 판정하고 답을 다시 쓴다 — 행이 섞인 표에서도 하나씩 판정한 것과 같아야 한다."""
    rnd = random.Random(240)
    bodies = ["B{r}*2", "$B$4*B{r}", "SUM(B$2:B{r})", "SUM(B{r}:B{s})", "Fixed!C{r}", "Rates!$C${s}", "$B{s}+C{r}",
              "Own!B{s}", "SUM(C:C)*B{r}"]
    for _ in range(30):
        a, b = list(range(12)), list(range(12))
        rnd.shuffle(b)
        for lines in (a, b):
            for _i in range(rnd.randrange(3)):
                lines.insert(rnd.randrange(len(lines)), None)
        ids_a, ids_b = ({k: i for i, k in enumerate(x) if k is not None} for x in (a, b))
        rows = ([(ids_a[k], ids_b[k]) for k in ids_a] + [(i, None) for i, k in enumerate(a) if k is None]
                + [(None, i) for i, k in enumerate(b) if k is None])
        kept = _same(rows)
        for i, j in rows * 2:
            if i is not None and j is not None:
                fa, fb = (rnd.choice(bodies).format(r=n + 1, s=rnd.randrange(1, 14)) for n in (i, j))
                args = (fa, 0, 0), (fb, 0, 0), (i, 3), (j, 3)
                assert kept(*args) == _same(rows)(*args), (fa, fb, i, j)


def test_filled_down_and_written_out_get_the_same_answer():
    """공유 수식은 첫 셀의 본문만 있다 — 지름길과 기억한 답이 셀마다 풀어 쓴 식을 하나씩 판정한 것과 같아야 한다."""
    rnd = random.Random(2401)

    def ref(r):
        s, lock, n = rnd.choice(["", "", "Fixed!", "Q1!"]), lambda: rnd.choice(["", "", "$"]), max(1, r + rnd.randint(-3, 1))
        return s + rnd.choice([f"{lock()}B{lock()}{n}", f"C{lock()}2:C{lock()}{n}", f"{lock()}{n}:{lock()}{n + 1}"])
    for _ in range(40):
        same, checked = _same(ROW_ADDED), 0
        pool = [(f"SUM({ref(r + 1)})*{ref(r + 1)}", r) for r in (rnd.randrange(2, 8) for _i in range(5))]
        for _i in range(40):
            ra, rb = rnd.choice([p for p in ROW_ADDED if p[0] is not None and p[0] > 1])
            sides = [(body, at - home, 0) for at, (body, home) in ((ra, rnd.choice(pool)), (rb, rnd.choice(pool)))]
            plain = [(cell_scan.formula_text((at, 4), f), 0, 0) for at, f in zip((ra, rb), sides)]
            if not any("#REF" in p[0] or "@" in p[0] for p in plain):
                checked += 1
                want = _same(ROW_ADDED)._judge(*plain, (ra, 4), (rb, 4))[0]
                assert same(*sides, (ra, 4), (rb, 4)) == same(*plain, (ra, 4), (rb, 4)) == want, plain
        assert checked


# ── 셀 찾기 ──────────────────────────────────────────────────────────────────

def test_formula_only_differences_two_files(tmp_path):
    head = ["Artikel", "Menge", "Summe"]
    a = [head] + [[f"SKU-{i}", 2, F("B%d*2" % (i + 1), 4)] for i in range(1, 6)]
    b = [head] + [[f"SKU-{i}", 2, F("B%d+2" % (i + 1), 4)] for i in range(1, 5)] + [["SKU-5", 2, 4]]
    notes = _pair(tmp_path, a, b)
    assert set(notes) == {(r, 2) for r in range(1, 6)}
    assert vn.count(notes) == (5, 0)
    assert vn.note_stops(notes) == [(1, 2)], "이어진 셀은 한 번만 멈춘다"
    assert vn.note_stops({p: n for p, n in notes.items() if p != (2, 2)}) == [(1, 2), (3, 2)]
    assert vn.stop_text(notes[1, 2], 1, 1) == "값 외 차이 1/1: 수식  | A: =B2*2  | B: =B2+2"
    assert vn.cell_tip(notes[5, 2]) == "수식이 다릅니다. 값이 같아 병합 대상이 아닙니다.\nA: =B6*2\nB: 수식 없음"


def test_rows_and_columns_inserted_or_sorted_give_no_notes(tmp_path):
    """행 · 열을 더하거나 정렬해도 식이 같으면 알리지 않는다 — 중복 키 · 빈 키 · 제목 줄이 있는 표도."""
    def table(ids, extra_col=False):
        head = ["City", "Net", "Gross"] if not extra_col else ["City", "Net", "Region", "Gross"]
        out = [head]
        for i, k in enumerate(ids, 2):
            row = [k, 10]
            out.append(row + (["EU"] if extra_col else []) + [F("ROUND(B%d*$B$2,0)" % i if k != "sum" else
                                                                "SUM(B2:B%d)" % (i - 1), 100)])
        return out
    ids = ["Lyon", "Porto", "Graz", "Turku", "Gdansk", "", "Lyon2", "Lyon2", "sum"]
    more = ids[:3] + ["Bergen"] + ids[3:]
    assert _pair(tmp_path, table(ids), table(more)) == {}
    assert _pair(tmp_path, table(ids), table(ids, True)) == {}
    assert _pair(tmp_path, table(ids), table(ids[:1] + ids[4:0:-1] + ids[5:])) == {}


def test_changed_cells_are_not_marked(tmp_path):
    a = [["id", "v"], [1, F("A2*2", 2)], [2, F("A3*2", 4)]]
    b = [["id", "v"], [1, F("A2*3", 3)], [2, F("A3*2", 4)]]
    assert _pair(tmp_path, a, b) == {}


def test_shared_master_and_followers(tmp_path):
    head = ["Lab", "Dose", "Double"]
    plain = [head] + [["L%d" % i, i, F("B%d*2" % (i + 1), i * 2)] for i in range(1, 6)]
    shared = [head] + [["L%d" % i, i, F("B2*2" if i == 1 else "", i * 2,
                                        ' t="shared" si="0"' + (' ref="C2:C6"' if i == 1 else ""))] for i in range(1, 6)]
    assert _pair(tmp_path, plain, shared) == {}
    plain[4][2] = F("B5+4", 8)
    notes = _pair(tmp_path, plain, shared)
    assert list(notes) == [(4, 2)]
    assert vn.stop_text(notes[4, 2], 1, 1).endswith("  | A: =B5+4  | B: =B5*2"), "공유 수식의 뒤 셀도 그 셀의 식으로 보인다"


def test_reference_into_another_sheet(tmp_path):
    main_a = [["id", "v"], [1, F("SUM(Rates!$B$2:$B$3)", 5)]]
    main_b = [["id", "v"], [1, F("SUM(Rates!$B$2:$B$4)", 5)]]
    rates = [["cur", "rate"], ["EUR", 2], ["JPY", 3]]
    assert set(_pair(tmp_path, {"Main": main_a, "Rates": rates}, {"Main": main_b, "Rates": rates}, "Main")) == {(1, 1)}
    longer = rates[:1] + [["CHF", 0]] + rates[1:]
    assert _pair(tmp_path, {"Main": main_a, "Rates": rates}, {"Main": main_b, "Rates": longer}, "Main") == {}
    # 시트 XML 은 달라도 값이 같으면 같은 시트다
    typed = [["cur", "rate"], ["EUR", F("1+1", 2)], ["JPY", 3]]
    assert set(_pair(tmp_path, {"Main": main_a, "Rates": rates}, {"Main": main_b, "Rates": typed}, "Main")) == {(1, 1)}
    # 한쪽에 없는 시트 — 이름이 다르면 식이 다른 것이고, 양쪽에 없으면 번호만으로는 알 수 없다
    assert _pair(tmp_path, {"Main": main_a}, {"Main": main_b}, "Main") == {}


def test_filled_row_references_after_a_row_was_added(tmp_path):
    """행을 추가하면서 아래로 다시 채워 환율 시트의 자리가 한 행씩 어긋난 표."""
    rates = [["cur", "rate"]] + [["C%d" % i, 1] for i in range(1, 9)]
    def book(ids, name):
        rows = [["id", "net"]] + [[k, F("Rates!B%d" % i, 1)] for i, k in enumerate(ids, 2)]
        return _book(tmp_path / name, {"Main": rows, "Rates": rates})
    notes = _compare([book(["p", "q", "s", "t"], "a.xlsx"), book(["p", "q", "r", "s", "t"], "b.xlsx")], "Main")[0]
    assert [vn.stop_text(notes[p], 1, 1).split("  | ")[1:] for p in sorted(notes)] == [
        ["A: =Rates!B4", "B: =Rates!B5"], ["A: =Rates!B5", "B: =Rates!B6"]]


def test_array_formulas_and_data_tables(tmp_path):
    def rows(f):
        return [["id", "v"], [1, f], [2, 3]]
    plain, array = F("SUM(A2:A3*2)", 6), F("SUM(A2:A3*2)", 6, ' t="array" ref="B2"')
    notes = _pair(tmp_path, rows(array), rows(plain))
    assert vn.stop_text(notes[1, 1], 1, 1).endswith("  | A: {=SUM(A2:A3*2)}  | B: =SUM(A2:A3*2)")
    assert _pair(tmp_path, rows(array), rows(F("SUM(A2:A3*2)", 6, ' ref="B2" t="array"'))) == {}
    table = lambda at: F("", 6, ' t="dataTable" ref="B2:B3" %s' % at)  # noqa: E731
    notes = _pair(tmp_path, rows(table('dt2D="1" dtr="1" r1="D1" r2="D2"')), rows(table('r1="D1"')))
    assert vn.stop_text(notes[1, 1], 1, 1).endswith("  | A: {=TABLE($D$1,$D$2)}  | B: {=TABLE(,$D$1)}")
    assert _pair(tmp_path, rows(table('dtr="0" r1="D1"')), rows(table('r1="D1"'))) == {}


def _linked(path, books, body, value=5):
    """외부 통합 문서를 참조하는 파일 — books = [1], [2] … 의 대상."""
    with zipfile.ZipFile(_book(str(path) + ".tmp", {"S": [["id", "v"], [1, F(body, value)]]})) as z:
        parts = {n: z.read(n).decode() for n in z.namelist()}
    n = range(1, len(books) + 1)
    parts["xl/workbook.xml"] = parts["xl/workbook.xml"].replace("</workbook>", "<externalReferences>%s</externalReferences></workbook>"
                                                                % "".join('<externalReference r:id="x%d"/>' % i for i in n))
    rel = '<Relationship Id="%s" Type="' + REL + '/%s" Target="%s"%s/>'
    parts["xl/_rels/workbook.xml.rels"] = parts["xl/_rels/workbook.xml.rels"].replace("</Relationships>", "".join(
        rel % ("x%d" % i, "externalLink", "externalLinks/externalLink%d.xml" % i, "") for i in n) + "</Relationships>")
    for i, book in zip(n, books):
        parts["xl/externalLinks/externalLink%d.xml" % i] = "<externalLink/>"
        parts["xl/externalLinks/_rels/externalLink%d.xml.rels" % i] = (
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">%s</Relationships>'
            % (rel % ("rId1", "externalLinkPath", _esc(book), ' TargetMode="External"')))
    with zipfile.ZipFile(path, "w") as z:
        for name, data in parts.items():
            z.writestr(name, data)
    return str(path)


@pytest.mark.parametrize("sheet", ["Plan (2)", "Umsatz, netto", "Q1''Q2", "Kurse"])
def test_linked_sheets_with_any_name(tmp_path, sheet):
    a, b = (_linked(tmp_path / name, [book], "'[1]%s'!$B$3" % sheet)
            for name, book in (("a.xlsx", "Budget 2023.xlsx"), ("b.xlsx", "Budget 2024.xlsx")))
    note = _compare([a, b])[0][1, 1]
    assert vn.stop_text(note, 1, 1).endswith(
        "  | A: ='[Budget 2023.xlsx]%s'!$B$3  | B: ='[Budget 2024.xlsx]%s'!$B$3" % (sheet, sheet))


def test_numbers_in_text_are_not_linked_workbooks(tmp_path):
    body = "\"Hinweis [1] neu!\"&$B$3"
    a, b = _linked(tmp_path / "a.xlsx", ["Budget 2023.xlsx"], body), _linked(tmp_path / "b.xlsx", [], body)
    assert _compare([a, b])[0] == {} and vn.file_differences(a, b) == ()


def test_linked_workbooks_are_compared_by_name(tmp_path):
    """[1] 은 파일마다 다른 문서일 수 있다. 폴더만 다른 것은 같은 문서로 본다."""
    a = _linked(tmp_path / "a.xlsx", ["Kurse%202025.xlsx", "Tax.xlsx"], "[1]Rates!$B$2*2")
    def notes(name, books, body):
        b = _linked(tmp_path / name, books, body)
        found = _compare([a, b])[0]
        assert vn.file_differences(a, b) == ((vn.FORMULA,) if found else ())
        return found
    assert notes("b.xlsx", ["Tax.xlsx", "file:///D:\\Data\\Kurse 2025.xlsx"], "[2]Rates!$B$2*2") == {}
    got = notes("c.xlsx", ["Kurse%202026.xlsx", "Tax.xlsx"], "[1]Rates!$B$2*2")
    assert vn.stop_text(got[1, 1], 1, 1).endswith("  | A: =[Kurse 2025.xlsx]Rates!$B$2*2  | B: =[Kurse 2026.xlsx]Rates!$B$2*2")
    assert len(notes("d.xlsx", ["Kurse%202025.xlsx", "Tax.xlsx"], "[2]Rates!$B$2*2")) == 1
    # 연결 정보를 읽을 수 없으면 번호로는 알 수 없다
    assert _pair(tmp_path, [["id"], [F("[1]Rates!B2", 5)]], [["id"], [F("[2]Rates!B2", 5)]], key_col=-1) == {}


def test_result_kind_of_the_same_formula_is_not_reported(tmp_path):
    """다시 계산하기 전까지 결과의 종류가 다르게 저장되어 있을 뿐이다."""
    a, b = [["id", "v"], [1, F("A2", 1)]], [["id", "v"], [1, F("A2", "1")]]
    assert _pair(tmp_path, a, b) == {}
    assert vn.file_differences(str(tmp_path / "a.xlsx"), str(tmp_path / "b.xlsx")) == ()


def test_value_kinds(tmp_path):
    a = [["id", "v"], [1, 1], [2, True], [3, E("#N/A")], [4, ""], [5, "same"], [6, 7]]
    b = [["id", "v"], [1, "1"], [2, "true"], [3, "#N/A"], [4, None], [5, "same"], [6, 7]]
    notes = _pair(tmp_path, a, b)
    assert {pos: n.values for pos, n in notes.items()} == {
        (1, 1): (KIND_NUMBER, KIND_TEXT), (2, 1): (KIND_BOOL, KIND_TEXT), (3, 1): (KIND_ERROR, KIND_TEXT)}
    assert vn.count(notes) == (0, 3)
    assert vn.cell_tip(notes[1, 1]) == "값 종류가 다릅니다. 값이 같아 병합 대상이 아닙니다.\nA: 숫자\nB: 텍스트"
    assert vn._untyped_kind("2026-03-01 00:00:00") == KIND_DATE


def test_value_kinds_follow_moved_rows_and_columns(tmp_path):
    a = [["id", "x", "y"], ["p", 1, 5], ["q", 2, 6], ["r", 3, 7]]
    b = [["id", "new", "x", "y"], ["r", 0, 3, 7], ["s", 0, 9, 9], ["q", 0, "2", 6], ["p", 0, 1, "5"]]
    notes, matrix, _rows = _compare([_book(tmp_path / "a.xlsx", {"S": a}), _book(tmp_path / "b.xlsx", {"S": b})])
    assert sorted(matrix[r][c][1] for r, c in notes) == ["2", "5"]
    assert all(n.values == (KIND_NUMBER, KIND_TEXT) for n in notes.values())


def test_formula_wins_over_kind(tmp_path):
    notes = _pair(tmp_path, [["id", "v"], [1, F("A2&\"\"", "1")]], [["id", "v"], [1, 1]])
    assert notes[1, 1].kind == vn.FORMULA and vn.count(notes) == (1, 0)


def test_three_files(tmp_path):
    def rows(second, third):
        return [["id", "v", "w"], [1, F("A2*1", 1), 5], [2, second, 6], [3, 3, third]]
    paths = [_book(tmp_path / (n + ".xlsx"), {"S": r}) for n, r in
             (("left", rows(F("A3+0", 2), 7)), ("base", rows(F("A3*1", 2), 7)), ("right", rows(F("A3*1", 2), "7")))]
    notes, _m, _r = _compare(paths)
    names = ("왼쪽", "가운데", "오른쪽")
    assert set(notes) == {(2, 1), (3, 2)}
    assert vn.stop_text(notes[2, 1], 1, 2, names) == "값 외 차이 1/2: 수식  | 왼쪽: =A3+0  | 가운데: =A3*1  | 오른쪽: =A3*1"
    assert notes[3, 2].values == (KIND_NUMBER, KIND_NUMBER, KIND_TEXT)
    # 한쪽이 가운데와 똑같은 시트여도 나머지는 확인한다
    notes, _m, _r = _compare([paths[1], paths[1], paths[2]])
    assert notes[3, 2].values == (KIND_NUMBER, KIND_NUMBER, KIND_TEXT)


def test_same_sheet_xml_is_not_unpacked(tmp_path, monkeypatch):
    rows = [["id", "v"], [1, F("A2*2", 2)]]
    a, b = (_book(tmp_path / n, {"S": rows, "T": [[t]]}) for n, t in (("a.xlsx", "x"), ("b.xlsx", "y")))
    tables = [loaders.load_values_any(p, None, "S") for p in (a, b)]
    matrix, meta = compute_diff(*tables)
    monkeypatch.setattr(loaders, "_sheet_xml", lambda *_a: pytest.fail("시트를 풀었다"))
    assert vn.compare_cells((a, b), "S", tables, matrix, meta, None) == {}


def test_other_formats_are_not_checked(tmp_path):
    x = _book(tmp_path / "a.xlsx", {"S": [["id", "v"], [1, 1]]})
    (tmp_path / "b.csv").write_text("id,v\n1,1\n", encoding="utf-8")
    (tmp_path / "c.json").write_text('[{"id": 1, "v": "1"}]', encoding="utf-8")
    csv, js = str(tmp_path / "b.csv"), str(tmp_path / "c.json")
    for pair in ((x, csv), (csv, x), (x, js), (js, x), (js, csv), (csv, csv)):
        assert _compare(pair)[0] == {}, pair


def test_limits_and_stop(tmp_path, monkeypatch):
    a = [["id", "v"]] + [[i, F("A%d*2" % (i + 1), i * 2)] for i in range(1, 9)]
    b = [["id", "v"]] + [[i, F("A%d+%d" % (i + 1, i), i * 2)] for i in range(1, 9)]
    with pytest.raises(vn.Stopped):
        _pair(tmp_path, a, b, stop=lambda: True)
    for name, value in (("MAX_SHEET", 100), ("MAX_FORMULAS", 7)):
        with monkeypatch.context() as m, pytest.raises(vn.TooLarge, match="시트가 커서 수식과 값 종류는 확인하지 않음"):
            m.setattr(vn, name, value)
            _pair(tmp_path, a, b)
    monkeypatch.setattr(vn, "MAX_JSON", 1)
    (tmp_path / "a.json").write_text('[{"id": 1}]')
    (tmp_path / "b.json").write_text('[{"id": "1"}]')
    paths = [str(tmp_path / n) for n in ("a.json", "b.json")]
    with pytest.raises(vn.TooLarge, match="파일이 커서 값 종류는 확인하지 않음"):
        _compare(paths)
    assert vn.file_differences(*paths) == ()


# ── 다른 프로그램이 만든 시트 XML ───────────────────────────────────────────────

ODD = {
    "이름공간 접두": lambda x: x.replace("<", "<x:").replace("<x:/", "</x:").replace("<x:?", "<?").replace("xmlns=", "xmlns:x="),
    "작은따옴표": lambda x: x.replace('"', "'"),
    "좌표 없음": lambda x: re.sub(r'<(c|row) r="\w+"', r"<\1", x),
    "좌표가 뒤에 옴": lambda x: re.sub(r'<c (r="\w+")', r'<c s="0" \1', x),
    "주석": lambda x: x.replace("<sheetData>", "<sheetData><!-- report -->"),
    "태그 사이 줄바꿈": lambda x: x.replace("><", ">\n<"),
}


@pytest.mark.parametrize("name", ODD)
def test_other_writers(tmp_path, name):
    def rows(op, last):
        return [["id", "v", "w"], [1, F("A2%s2" % op, 2), 3], [2, F("A3*2", 4), last], [3, "x & y", 7]]
    a, b = _sheet(rows("*", 5)), _sheet(rows("+", "5"))
    plain = _pair(tmp_path, a, b)
    assert set(plain) == {(1, 1), (2, 2)}
    assert _pair(tmp_path, ODD[name](a), b) == plain
    assert _pair(tmp_path, a, ODD[name](a)) == {}


def test_scan_and_xml_reading_agree():
    x = _sheet([["h", F('IF(A1<3,"a & b","")', "a")], [1, F("B1*2", 2, ' t="shared" ref="B2:B3" si="4"')],
                [2, F("", 4, ' t="shared" si="4"')], [True, E("#DIV/0!"), "t"]]).encode()
    scanned = cell_scan.formulas_and_texts(x)
    assert scanned == cell_scan.formulas_and_texts(x.replace(b"<sheetData>", b"<sheetData><!-- -->"))
    formulas, texts = scanned
    assert formulas == {(0, 1): ('IF(A1<3,"a & b","")', 0, 0), (1, 1): ("B1*2", 0, 0), (2, 1): ("B1*2", 1, 0)}
    assert texts == {0: 0b11, 3: 0b100}
    assert cell_scan.formulas_and_texts(b"<x/>") == ({}, {})


# ── JSON ─────────────────────────────────────────────────────────────────────

def _json_pair(tmp_path, a, b, **kw):
    paths = []
    for n, v in (("a.json", a), ("b.json", b)):
        (tmp_path / n).write_text(json.dumps(v), encoding="utf-8")
        paths.append(str(tmp_path / n))
    return _compare(paths, **kw)


def test_json_kinds_in_records(tmp_path):
    a = [{"id": 1, "v": 1, "b": True, "n": None, "l": [1], "same": 1, "x": 5}, {"id": 2, "v": 2, "x": None}]
    b = [{"id": 1, "v": "1", "b": "true", "n": "", "l": "[1]", "same": 1.0, "x": 5}, {"id": 2, "v": 2}]
    notes, matrix, _rows = _json_pair(tmp_path, a, b)
    head = {c: cell[1] or cell[2] for c, cell in enumerate(matrix[0])}
    assert {head[c]: n.values for (r, c), n in notes.items()} == {
        "v": (KIND_NUMBER, KIND_TEXT), "b": (KIND_BOOL, KIND_TEXT), "n": (KIND_NULL, KIND_TEXT), "l": ("배열", KIND_TEXT)}
    assert all(r == 1 for r, _c in notes), "1 과 1.0, 레코드에 없는 항목은 알리지 않는다"


def test_json_kinds_outside_the_table_and_with_another_key(tmp_path):
    def doc(version, qty):
        return {"version": version, "meta": {"owner": "ops"}, "rows": [{"name": "bolt", "qty": qty}, {"name": "nut", "qty": 4}]}
    a, b = doc(3, 7), doc("3", "7")
    for key in (0, 1):
        paths = [str(tmp_path / n) for n in ("a.json", "b.json")]
        _json_pair(tmp_path, a, b)
        tables = [loaders.with_extra_keys(loaders.load_values_any(p), key) for p in paths]
        matrix, rows = compute_diff(*tables, key)
        notes = vn.compare_cells(paths, None, tables, matrix, rows, None)
        assert sorted(matrix[r][c][1] for r, c in notes) == ["3", "7"], key
    assert vn.file_differences(*paths) == (vn.KIND,)


def test_json_paths_and_values_flattened(tmp_path):
    notes, matrix, _rows = _json_pair(tmp_path, {"a": 1, "b": {}, "c": [True]}, {"a": "1", "b": "{}", "c": [True]})
    assert sorted(matrix[r][c][1] for r, c in notes) == ["1", "{}"]


# ── 순서 ─────────────────────────────────────────────────────────────────────

def test_moved_rows():
    rows = [["id", "v"]] + [[str(i), "x"] for i in range(6)]
    def moved(b, key_col=0):
        return vn.moved_rows(compute_diff(rows, b, key_col)[1], 0, 0, 1)
    assert moved(rows) == 0
    assert moved(rows[:1] + rows[:0:-1]) == 5
    assert moved(rows[:1] + [rows[3]] + rows[1:3] + rows[4:]) == 1
    assert moved(rows[:3] + [["new", "x"]] + rows[4:]) == 0
    assert moved(rows[:1] + rows[:0:-1], -1) == 0, "행 순서로 비교하면 순서가 다른 행은 없다"
    left = rows[:1] + rows[:0:-1]
    meta = compute_diff3(left, rows, rows)[1]
    assert [vn.moved_rows(meta, 0, 1, side) for side in (0, 2)] == [5, 0]


def test_sheet_order(tmp_path):
    def book(name, sheets):
        return _book(tmp_path / name, {s: [["x"]] for s in sheets})
    a = book("a.xlsx", ["Jan", "Feb", "Mar"])
    assert vn.sheet_order_differs(a, book("b.xlsx", ["Feb", "Jan", "Mar"]))
    assert not vn.sheet_order_differs(a, book("c.xlsx", ["Jan", "New", "Mar"]))


# ── 문구 ─────────────────────────────────────────────────────────────────────

def test_summary_text():
    assert vn.summary_text(4, 2, (3,), (True,), (True,)) == "값 외 차이: 수식 4개 · 값 종류 2개 · 행 순서 3개 · 시트 순서 · 매크로"
    assert vn.summary_text(0, 0) == ""
    assert vn.summary_text(0, 1) == "값 외 차이: 값 종류 1개"
    names = ("왼쪽", "오른쪽")
    assert vn.summary_text(4, 0, (3, 1), (False, True), (True, False), names) == (
        "값 외 차이: 수식 4개 · 행 순서(왼쪽 3개, 오른쪽 1개) · 시트 순서(오른쪽) · 매크로(왼쪽)")
    assert vn.summary_text(0, 0, (0, 0), (False, False), (False, False), names) == ""


def test_long_formula_is_cut():
    note = vn.Note(vn.FORMULA, ("_xlfn.CONCAT(" + "A1," * 200 + "A1)", "A1\n + 1"))
    tip = vn.cell_tip(note).split("\n")
    assert tip[1].startswith("A: =CONCAT(A1,") and tip[1].endswith("…") and len(tip[1]) < 210
    assert vn.stop_text(note, 2, 3).endswith("  | B: =A1 + 1"), "상태바에서는 한 줄이다"


# ── 값이 같은 시트 · 파일 ──────────────────────────────────────────────────────

def test_file_differences(tmp_path):
    rows = [["id", "v"], [1, F("A2*2", 2)], [2, 4]]
    def book(name, v=F("A2*2", 2), w=4, macro=None, second="x"):
        return _book(tmp_path / name, {"S": [["id", "v"], [1, v], [2, w]], "T": [[second], [F("S!B2", 2)]]}, macro)
    a = _book(tmp_path / "a.xlsx", {"S": rows, "T": [["x"], [F("S!B2", 2)]]})
    assert vn.file_differences(a, book("same.xlsx")) == ()
    assert vn.file_differences(a, book("f.xlsx", F("A2+1", 2))) == (vn.FORMULA,)
    assert vn.file_differences(a, book("k.xlsx", w="4")) == (vn.KIND,)
    assert vn.file_differences(a, book("m.xlsm", 2, "4", _project({"Module1": "Sub A()\r\nEnd Sub\r\n"}))) == (
        vn.FORMULA, vn.KIND, vn.MACRO)
    assert vn.sheet_differences(a, book("f2.xlsx", F("A2+1", 2)), "T") == set()


def test_sheet_differences_ignore_references_into_changed_sheets(tmp_path):
    a, b = (_book(tmp_path / n, {"S": [["x"], [F("SUM(Log!$A$1:$A$%d)" % last, 1)]], "Log": [[1]]})
            for n, last in (("a.xlsx", 5), ("b.xlsx", 6)))
    assert vn.sheet_differences(a, b, "S") == {vn.FORMULA}
    assert vn.sheet_differences(a, b, "S", unchanged=lambda p: p != vn.sheet_prefix("Log")) == set()


# ── 매크로 ───────────────────────────────────────────────────────────────────

def _pack(code: bytes) -> bytes:
    """[MS-OVBA] 압축 — 되풀이되는 글자는 복사 토큰으로 적는다."""
    out = bytearray(b"\x01")
    for base in range(0, len(code), 4096):
        chunk, body, at = code[base:base + 4096], bytearray(), 0
        while at < len(chunk):
            flags, tokens = 0, bytearray()
            for bit in range(8):
                if at >= len(chunk):
                    break
                bits = max((at - 1).bit_length(), 4) if at else 4
                n = 0
                if at:
                    longest = min((0xFFFF >> bits) + 3, len(chunk) - at)
                    for src in range(max(0, at - (1 << bits)), at):
                        k = 0
                        while k < longest and chunk[src + k] == chunk[at + k]:
                            k += 1
                        if k > n:
                            n, back = k, at - src
                if n >= 3:
                    flags |= 1 << bit
                    tokens += struct.pack("<H", back - 1 << 16 - bits | n - 3)
                    at += n
                else:
                    tokens.append(chunk[at])
                    at += 1
            body.append(flags)
            body += tokens
        out += struct.pack("<H", 0xB000 | len(body) - 1) + body
    return bytes(out)


END, FREE = 0xFFFFFFFE, 0xFFFFFFFF


def _cfb(streams) -> bytes:
    """[(이름, 바이트)] → 복합 파일. 4096바이트보다 작은 것은 미니 스트림에 넣는다."""
    fat, sectors = [], []

    def put(data):
        if not data:
            return END
        first = len(sectors)
        for i in range(0, len(data), 512):
            sectors.append(data[i:i + 512].ljust(512, b"\0"))
            fat.append(len(sectors))
        fat[-1] = END
        return first
    mini, mini_fat, entries = bytearray(), [], []
    for name, data in streams:
        if len(data) >= 4096:
            entries.append((name, 2, put(data), len(data)))
        else:
            first = len(mini_fat) if data else END
            for i in range(0, len(data), 64):
                mini += data[i:i + 64].ljust(64, b"\0")
                mini_fat.append(len(mini_fat) + 1)
            if data:
                mini_fat[-1] = END
            entries.append((name, 2, first, len(data)))
    entries.insert(0, ("Root Entry", 5, put(bytes(mini)), len(mini)))
    entries += [("", 0, 0, 0)] * (-len(entries) % 4)
    raw = b"".join(n.encode("utf-16-le").ljust(64, b"\0") + struct.pack("<HB", 2 * len(n) + 2 if n else 0, kind) + b"\0" * 49
                   + struct.pack("<IQ", first, size) for n, kind, first, size in entries)
    dir_at = put(raw)
    mini_at = put(struct.pack("<%dI" % len(mini_fat), *mini_fat).ljust(-(-len(mini_fat) // 128) * 512, b"\xff"))
    n_fat = n_more = 0                                  # 109개를 넘는 FAT 섹터의 번호는 DIFAT 섹터에 이어 적는다
    while n_fat * 128 < len(sectors) + n_fat + n_more:
        n_fat += 1
        n_more = -(-max(n_fat - 109, 0) // 127)
    first = len(sectors)
    at = list(range(first, first + n_fat)) + [FREE] * (109 + n_more * 127 - n_fat)
    more = b"".join(struct.pack("<128I", *at[109 + i * 127:236 + i * 127], first + n_fat + i + 1 if i + 1 < n_more else END)
                    for i in range(n_more))
    fat += [0xFFFFFFFD] * n_fat + [0xFFFFFFFC] * n_more
    fat += [FREE] * (n_fat * 128 - len(fat))
    head = (b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\0" * 16
            + struct.pack("<HHHHH", 0x3E, 3, 0xFFFE, 9, 6) + b"\0" * 6
            + struct.pack("<IIIIIIIII", 0, n_fat, dir_at, 0, 4096, mini_at, 1, first + n_fat if n_more else END, n_more)
            + struct.pack("<109I", *at[:109]))
    return head + b"".join(sectors) + struct.pack("<%dI" % len(fat), *fat) + more


def _project(modules, cache=b"\x01\x16\x03"):
    """{모듈: 코드} → vbaProject.bin. cache 는 저장할 때마다 바뀌는 앞부분이다."""
    streams = [("dir", b"\x01\x00\xb0" + cache), ("_VBA_PROJECT", cache * 40)]
    for name, code in modules.items():
        text = 'Attribute VB_Name = "%s"\r\n%s' % (name, code)
        streams.append((name, cache * 9 + _pack(text.encode("cp1252"))))
    return _cfb(streams)


CODE = 'Option Explicit\r\nSub Totals()\r\n    MsgBox "Fertig"\r\nEnd Sub\r\n'
LONG = CODE + "".join("' Zeile %d: Summe der Spalte %d\r\n" % (i, i * 7) for i in range(600))


def _macros(tmp_path, a, b):
    return vba.macros_differ(*(_book(tmp_path / n, {"S": [["x"]]}, m) for n, m in (("a.xlsm", a), ("b.xlsm", b))))


def test_macro_code_only(tmp_path):
    a = _project({"Module1": CODE, "Report": LONG})
    assert vba._codes(a)["Report"].count(b"zeile") == 600, "긴 코드(여러 토막 · 일반 섹터)도 끝까지 푼다"
    assert not _macros(tmp_path, a, _project({"Module1": CODE, "Report": LONG}, cache=b"\x99\x01\x02\x03")), "캐시만 다름"
    assert _macros(tmp_path, a, _project({"Module1": CODE.replace("Fertig", "fertig"), "Report": LONG})), "문자열"
    assert not _macros(tmp_path, a, _project({"Module1": CODE.replace("Totals", "TOTALS"), "Report": LONG})), "대소문자"
    assert not _macros(tmp_path, a, _project({"Module1": CODE, "Report": LONG, "Sheet9": 'Attribute VB_Base = "0"\r\n'})), "빈 모듈"
    assert _macros(tmp_path, a, _project({"Module1": CODE})), "모듈을 지움"
    assert _macros(tmp_path, a, _project({"Module2": CODE, "Report": LONG})), "모듈 이름"


def test_macro_in_a_large_project():
    """FAT 의 자리가 머리에 다 들어가지 않는 7MB 넘는 파일."""
    data = _cfb([("Pictures", b"\x5a" * (15 << 20)), ("M", _pack(b'Attribute VB_Name = "M"\r\nDim Total\r\n'))])
    assert vba._codes(data) == {"M": b"dim total"}


def test_macro_on_one_side(tmp_path):
    assert _macros(tmp_path, None, _project({"Module1": CODE}))
    assert not _macros(tmp_path, None, _project({"Sheet1": ""}))
    assert not _macros(tmp_path, None, None)


def test_unreadable_macros_are_not_reported(tmp_path):
    good = _project({"Module1": CODE})
    for bad in (b"", b"not a project", good[:700], good[:-600], _cfb([("dir", b"abc")])):
        assert not _macros(tmp_path, good, bad) or bad == b""
    (tmp_path / "x.xlsm").write_bytes(b"not a zip")
    assert not vba.macros_differ(str(tmp_path / "x.xlsm"), str(tmp_path / "missing.xlsm"))


def _quick(data):
    """읽든 못 읽든 정해진 시간 안에 끝난다. 던질 수 있는 예외는 macros_differ 가 모두 잡는 것이어야 한다."""
    start = time.perf_counter()
    try:
        out = vba._codes(data)
        assert sum(map(len, out.values())) <= vba._MAX_CODE
    except Exception:  # noqa: BLE001
        pass
    assert time.perf_counter() - start < 5


def test_macro_decompression_bomb():
    """6바이트가 4096바이트로 풀리는 토막을 끝없이 이어도 정한 크기에서 멈춘다."""
    head = _pack(b'Attribute VB_Name = "M"\r\n')
    bomb = struct.pack("<H", 0xB003) + b"\x02a" + struct.pack("<H", 0x0FFC)
    assert vba._decompress(b"\x01" + bomb, 0, 1 << 20) == b"a" * 4096
    with pytest.raises(ValueError):
        vba._decompress(head + bomb * 100_000, 0, vba._MAX_CODE)
    with pytest.raises(ValueError):
        vba._decompress(b"\x01" + struct.pack("<H", 0xB003) + b"\x02a" + struct.pack("<H", 0x0FFF), 0, 1 << 20)
    _quick(_cfb([("M%d" % i, head + bomb * 20_000) for i in range(5)]))


def test_macro_sector_loops_and_false_sizes():
    data = bytearray(_project({"Module1": CODE, "Report": LONG}))
    fat_at = (struct.unpack_from("<I", data, 76)[0] + 1) * 512
    n = struct.unpack_from("<%dI" % ((len(data) - fat_at) // 4), data, fat_at)
    for i, nxt in enumerate(n[:200]):
        if nxt == END:
            loop = bytearray(data)
            struct.pack_into("<I", loop, fat_at + 4 * i, 0)        # 끝을 처음으로 이어 돌게 한다
            _quick(bytes(loop))
    for at, value in ((30, 0xFFFF), (30, 0), (32, 0xFFFF), (44, 0xFFFFFFF0), (48, 0xFFFFFFF0), (56, 0xFFFFFFFF), (68, 0), (68, 3)):
        bad = bytearray(data)
        struct.pack_into("<H" if at < 40 else "<I", bad, at, value)
        _quick(bytes(bad))
    # 모든 스트림이 파일 전체를 차지한다고 적은 목록
    many = bytearray(_cfb([("S%d" % i, b"x" * 5000) for i in range(400)]))
    dir_at = (struct.unpack_from("<I", many, 48)[0] + 1) * 512
    for i in range(1, 400):
        struct.pack_into("<I", many, dir_at + 128 * i + 120, len(many))
    _quick(bytes(many))


def test_macro_random_damage():
    rnd = random.Random(7)
    good = _project({"Module1": CODE, "Report": LONG})
    for _ in range(150):
        bad = bytearray(good)
        for _i in range(rnd.randrange(1, 8)):
            bad[rnd.randrange(rnd.choice((76, 600, len(bad))))] = rnd.randrange(256)
        _quick(bytes(bad[:rnd.randrange(1, len(bad) + 1)] if rnd.random() < .2 else bad))


def test_macro_part_size_limit(tmp_path, monkeypatch):
    a, b = (_book(tmp_path / n, {"S": [["x"]]}, _project({"M": c})) for n, c in (("a.xlsm", CODE), ("b.xlsm", CODE + "x")))
    assert vba.macros_differ(a, b)
    monkeypatch.setattr(vba, "_MAX_BIN", 1000)
    assert not vba.macros_differ(a, b)
