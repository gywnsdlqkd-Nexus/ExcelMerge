# -*- coding: utf-8 -*-
"""수식의 참조를 받는 파일의 행 · 열로 옮기는 규칙(formula_move) — 파일 없이 본다."""
import pytest

from excelmerge import formula_move as fm
from excelmerge.formula_move import ColMap, LineMap, Mover, Pair, Refuse, render, scan

FORMULAS = [
    'SUM(B2:B9)+$C$3*Sheet2!D4', "'작업 일지'!A1&\" 'x' =B2 \"", "'It''s'!$A:$C", "[2]Data!B7+'[1]My Book'!C1",
    '표1[[#This Row],[단가]]*표1[@수량]', '_xlfn.XLOOKUP(A2,Data!A:A,Data!B:B,"없음")', 'IF(A1="a""b",1.5E+3,TRUE)',
    '세율*2+Sheet1!세율', 'LOG10(A1)+R1C1+A1B', '1:3', '-$5:6', '{1,2;3,4}', 'SUM(1월:3월!B2)', "'2024'!B2", '#N/A+B2',
]


@pytest.mark.parametrize("body", FORMULAS)
def test_scanning_loses_nothing(body):
    tokens = scan(body)
    if all(t.kind != "bad" for t in tokens):
        assert render((body, 1, 0)) and render((render((body, 3, 2)), -3, -2)) == render((render((body, 0, 1)), 0, -1))


def test_what_counts_as_a_reference():
    refs = lambda body: [t.text for t in scan(body) if t.kind == "ref"]
    assert refs('LOG10(B2)+"C3"+단가!D4+A1B+세율') == ["B2", "D4"]
    assert refs("SUM($A$1:B2,C:C,5:$6)") == ["$A$1:B2", "C:C", "5:$6"]
    assert [t.kind for t in scan("B2#")] == ["ref", "bad"] and scan("#REF!+1")[0].kind == "bad"


def test_a_shared_formula_reads_from_its_own_cell():
    assert render(("SUM($B$2:B2)*C$1", 3, 1)) == "SUM($B$2:C5)*D$1"


@pytest.mark.parametrize("name, text", [("Data", "Data!"), ("단가표", "단가표!"), ("My Data", "'My Data'!"), ("It's", "'It''s'!"),
                                        ("2024", "'2024'!"), ("AB12", "'AB12'!"), ("R1", "'R1'!"), ("TRUE", "'TRUE'!")])
def test_sheet_names_are_quoted_when_excel_needs_it(name, text):
    assert fm.write_prefix(None, name) == text


# ── 행의 짝 ──────────────────────────────────────────────────────────────────
# 소스 1 은 머리글, 2~4 는 데이터, 5 는 합계다. 받는 파일에는 4 와 6(합계 바로 위)에 받는 파일에만 있는 행이 있다.
ROWS = LineMap([1, 2, 3, 4, 5], {1: 1, 2: 2, 3: 3, 4: 5, 5: 7}, [4, 6], head=1)


def test_a_range_covers_the_rows_that_only_the_target_has():
    assert ROWS.span(2, 4, own=5)[:2] == (2, 6)           # 합계가 바로 아래에 있다
    assert ROWS.span(2, 4, own=0)[:2] == (2, 5)           # 다른 곳에 있는 수식
    assert ROWS.span(2, 4, own=0, hint=(2, 6))[:2] == (2, 6)    # 받는 셀의 지금 수식이 6행까지 본다
    assert not ROWS.span(2, 4, own=5).same and ROWS.span(2, 3).same


def test_one_row_moves_with_its_pair_and_a_missing_one_is_refused():
    gone = LineMap([1, 2, 3, 4], {1: 1, 2: 2, 4: 3}, head=1)
    assert [ROWS.one(r) for r in (1, 4, 5, 6, 9)] == [1, 5, 7, 8, 9]
    with pytest.raises(Refuse, match="row"):
        Mover(Pair("S", gone, ColMap([1, 2], {1: 1, 2: 2}), list, list), "S", None, {}, World())(("B3", 0, 0), (4, 2), (3, 2))
    assert gone.span(2, 4)[:2] == (2, 3)                  # 범위는 남은 행들로 줄어든다


def test_an_open_ended_range_stays_open_ended():
    assert ROWS.span(2, 1000)[:2] == (2, 1000) and ROWS.span(1, fm.MAX_ROW)[:2] == (1, fm.MAX_ROW)
    assert ROWS.span(2, fm.MAX_ROW)[:2] == (2, fm.MAX_ROW)


def test_a_range_never_takes_in_a_row_that_was_outside_of_it():
    swapped = LineMap([1, 2, 3, 4], {1: 1, 2: 2, 3: 4, 4: 3}, head=1)
    assert swapped.span(2, 4)[:2] == (2, 4) and not swapped.span(2, 4).same
    with pytest.raises(Refuse, match="range"):
        swapped.span(2, 3)


def test_columns_keep_their_order_and_width():
    cols = ColMap([1, 2, 3, 4], {1: 1, 2: 3, 3: 4, 4: 5}, [2])
    assert cols.cols(2, 4) == (3, 5) and cols.cols(1, fm.MAX_COL) == (1, fm.MAX_COL)
    with pytest.raises(Refuse, match="col"):              # VLOOKUP 의 열 번호가 어긋난다
        cols.cols(1, 3)


# ── 수식 하나 ────────────────────────────────────────────────────────────────

class World:
    """받는 통합문서 — 이름 '세율' 과 표 '표1'(2~5행)만 있다."""
    def has_name(self, name, _sheet):
        return name == "세율"

    def table(self, name):
        from excelmerge.formula_merge import Table
        return Table("S", 2, 5, {"단가": 2, "수량": 3}) if name == "표1" else None


def _mover(rows=ROWS, grid=(), books=None):
    cols = ColMap([1, 2, 3, 4], {c: c for c in range(1, 5)})
    here = Pair("S", rows, cols, lambda: list(grid), lambda: list(grid))
    pairs = {"다른 시트": Pair("다른 시트", None, None, lambda: [["a", "1"]], lambda: [["a", "1"]])}

    def pair_of(name):
        if name not in pairs:
            raise Refuse(fm.SHEET)
        return pairs[name]
    return Mover(here, "S", pair_of, books or {}, World())


@pytest.mark.parametrize("body, wanted", [
    ("B4*$C$4", "B5*$C$5"), ("SUM(D$2:D4)", "SUM(D$2:D6)"), ("SUM(D4:D$2)", "SUM(D6:D$2)"), ("B:B", "B:B"),
    ("'다른 시트'!B1", "'다른 시트'!B1"), ("S!B4", "S!B5"), ("표1[[#This Row],[단가]]*2", "표1[[#This Row],[단가]]*2"), ("SUM(표1[수량])*세율", "SUM(표1[수량])*세율"),
    ('IF(B4="B4",[2]Data!B4,0)', 'IF(B5="B4",[1]Data!B4,0)'), ("_xlfn.XLOOKUP(A4,A:A,B:B)", "_xlfn.XLOOKUP(A5,A:A,B:B)"),
])
def test_a_formula_moves(body, wanted):
    at, own = ((4, 5), (5, 5)) if "#This Row" in body else ((5, 4), (7, 4))
    assert _mover(books={2: 1})((body, 0, 0), at, own).text == wanted


@pytest.mark.parametrize("body, reason", [
    ("없는이름*2", "name"), ("없는표[단가]", "table"), ("표1[없는열]", "table"), ("사용자함수(B2)", "function"), ("없는시트!B2", "sheet"),
    ("[3]Data!B2", "book"), ("SUM('1월:3월'!B2)", "kind"), ("B2#", "kind"), ("#REF!+1", "kind"),
    ("SUM(D2:D5)", "cycle"), pytest.param("LEN(\"" + "가" * fm.MAX_FORMULA + "\")", "limit", id="8192"),
])
def test_a_formula_that_cannot_move_says_why(body, reason):
    rows = LineMap([1, 2, 3, 4, 5], {1: 1, 2: 2, 3: 3, 4: 4, 5: 8}, [5], head=1)
    with pytest.raises(Refuse) as e:
        _mover(rows)((body, 0, 0), (6, 4), (6, 4))
    assert e.value.args[0] == reason


def test_a_result_that_depends_on_the_place_is_marked():
    mover = _mover()
    risky = lambda body, at=(4, 4), own=(5, 4): mover((body, 0, 0), at, own).risky
    assert risky("ROW()-1") and not risky("ROW()-1", (2, 4), (2, 4))
    assert risky("INDEX(B2:B4,3)") and risky("OFFSET(B4,-1,0)") and risky("NPV(0.1,B2:B4)")
    assert not risky("SUM(B2:B4)") and not risky("B4*2")
