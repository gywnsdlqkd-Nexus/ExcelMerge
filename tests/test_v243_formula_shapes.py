# -*- coding: utf-8 -*-
"""'수식 포함' 저장(v243) — 실제 문서에 흔한 모양의 수식. 기대값은 모두 Excel 로 다시 계산해 확인한 것이다."""
import re

import pytest

from excelmerge import value_notes
from excelmerge.formula_move import scan
from formula_sim import merge, write_book

KEY = [["ID", "값"], *[[f"K{i}", i * 5] for i in range(1, 7)]]


def _save(tmp_path, a, b, *, names=(), edit=None, **kw):
    paths = [str(tmp_path / f"{n}.xlsx") for n in ("a", "b", "out")]
    shown = {s: [["7" if str(v)[:1] == "=" else str(v) for v in row] for row in rows] for s, rows in a.items()}
    write_book(paths[0], a, names=names, shown=shown, edit=edit)
    write_book(paths[1], b, names=names, shown={s: [["1" if str(v)[:1] == "=" else str(v) for v in row] for row in rows] for s, rows in b.items()})
    return merge(*paths, **kw)


def _one(tmp_path, formula, others_a, others_b=None, **kw):
    """S!B2 의 수식 하나를 병합한다."""
    return _save(tmp_path, {"S": [["ID", "결과"], ["K3", "=" + formula]], **others_a}, {"S": [["ID", "결과"], ["K3", 0]], **(others_b or others_a)}, **kw)


def _with(at, value, rows=KEY):
    rows = [list(r) for r in rows]
    rows[at[0] - 1][at[1] - 1] = value
    return rows


@pytest.mark.parametrize("name", ["📊", "★현황", "※참고", "가·나", "売上・費用", "가★", "№1", "Sheet_1.2"])
def test_a_sheet_name_with_symbols_is_one_name(name):
    """Excel 은 이런 이름을 따옴표 없이 적는다. 값 외 차이도 그 시트의 참조로 읽는다 — 이 시트의 행처럼 밀리지 않는다."""
    token, = scan(name + "!B3")
    assert (token.kind, token.sheet, token.text) == ("ref", name, "B3")
    same = value_notes.SameFormula(int.__eq__, int.__eq__, lambda prefix: prefix == value_notes.sheet_prefix(name), "S!")
    assert not same((name + "!B3", 0, 0), (name + "!B2", 0, 0), (2, 1), (1, 1)) and same(("B3", 0, 0), ("B2", 0, 0), (2, 1), (1, 1))


def test_wide_spaces_are_not_part_of_a_name():
    assert [t.kind for t in scan("A1\u3000+\xa0B1")] == ["ref", "text", "ref"]


def test_names_that_look_like_a_cell_beyond_the_sheet():
    assert [t.kind for t in scan("YTD2026")] == ["name"] and [t.kind for t in scan("XFD1048576")] == ["ref"]


@pytest.mark.parametrize("name", ["name", "table"])
def test_a_sheet_may_be_called_name_or_table(tmp_path, name, qapp):
    assert _one(tmp_path, f"{name}!B3*2", {name: KEY}).formulas() == {"B2": f"={name}!B3*2"}


LEDGER = lambda names, f="=SUM(B2:B{n})": [["항목", "금액"], *[[n, 10] if n else [] for n in names], ["합계", f.format(n=len(names) + 1)]]


@pytest.mark.parametrize("a, b, wanted", [
    (["가", "새A", "나"], ["가", "나", "새B"], "=SUM(B2:B4,B6)"),                       # 양쪽이 각자 행을 추가했다
    (["가", "새A", "나"], ["새B", "가", "나"], "=SUM(B2:B4,B6)"),
    (["가", "나", "새A", "", "", ""], ["가", "나", "", "", "", ""], "=SUM(B2:B7,B9)"),    # 빈 품목 줄이 있는 양식
])
def test_a_total_in_pieces_keeps_the_rows_up_to_the_total(tmp_path, a, b, wanted, qapp):
    got = _save(tmp_path, {"S": LEDGER(a)}, {"S": LEDGER(b)}, delete=False)
    assert got.formulas()[f"B{len(b) + 2}"] == wanted and bool(got.result.differs) == ("새B" in b)


def test_a_number_column_that_was_left_out_still_follows_the_row(tmp_path, qapp):
    rows = lambda names, f: [["품명", "No", "수량", "금액"], *[[n, i, 10 * i, f.format(r=i + 1)] for i, n in enumerate(names, 1)]]
    got = _save(tmp_path, {"S": rows("가새나다라마바사", '=IF(B{r}="","",C{r}*2)')}, {"S": rows("가나다라마바사", '=IF(B{r}="","",C{r})')},
                cols={3}, insert=False)
    assert got.formulas()["D3"] == '=IF(B3="","",C3*2)' and got.formulas()["D8"] == '=IF(B8="","",C8*2)'


@pytest.mark.parametrize("start, balance", [("", "=OFFSET(D{r},-1,0)+B{r}"), ("", "=INDEX(D:D,ROW()-1)+B{r}"), ("=OFFSET(D{r},-1,0)", "=C{r}+B{r}")])
def test_a_base_cell_is_not_a_circle(tmp_path, start, balance, qapp):
    """OFFSET · INDEX 는 첫 인수의 칸을 읽지 않는다 — Excel 도 순환으로 보지 않는다."""
    rows = lambda v: [["ID", "입고", "기초", "잔액"], ["a", v, "", "=B2"], *[[k, 2, start.format(r=r), balance.format(r=r)] for r, k in enumerate("bcd", 3)]]
    got = _save(tmp_path, {"S": rows(5)}, {"S": rows(1)})
    assert got.result.kept >= 4 and not got.result.values


GAP, END = [["ID", "더", "값"], *[[k, 1, v] for k, v in KEY[1:]]], [[*r, "끝"] for r in KEY]
NEW = _with((7, 2), 31)                                   # 값 하나가 바뀌어 Ref 도 함께 저장한다


@pytest.mark.parametrize("formula, a, b, told", [
    ("MATCH(\"값\",Ref!1:1,0)", NEW, GAP, True), ("SUM(Ref!3:3)", NEW, GAP, True),
    ("VLOOKUP(A2,Ref!A:Z,2,0)", NEW, END, False), ("COUNTA(Ref!A:Z)", NEW, END, True),
    ("SUM(SUMIF(Ref!A2:A7,{\"K3\",\"K4\"},Ref!B2))", _with((4, 2), 99), KEY, True),
    ("INDEX(Ref!B3:B7,MATCH(A2,Ref!A2:A6,0))", _with((5, 2), 99), KEY, True),
])
def test_what_a_reference_really_reads(tmp_path, formula, a, b, told, qapp):
    got = _one(tmp_path, formula, {"Ref": a}, {"Ref": b}, jobs=("Ref",) if a is NEW else ())
    assert not got.result.values and bool(got.result.differs) == told


def test_a_three_dimensional_reference_reads_every_sheet_between(tmp_path, qapp):
    a = {"1월": KEY, "2월": _with((3, 2), 700), "3월": KEY}
    got = _one(tmp_path, "합", a, {"1월": KEY, "2월": KEY, "3월": KEY}, names=[("합", "SUM('1월:3월'!$B$3)")])
    assert got.formulas() == {"B2": "=합"} and len(got.result.differs) == 1


def test_a_subtotal_saved_as_a_value_changes_the_grand_total(tmp_path, qapp):
    rows = lambda f, t: {"S": [["ID", "값"], ["a", 1], ["b", 2], ["소계", f], ["총계", t]]}
    got = _save(tmp_path, rows("=SUBTOTAL(9,B2:B3)", "=SUBTOTAL(9,B2:B4)"), rows(7, 1), cells={(4, 1)})
    assert got.formulas()["B5"] == "=SUBTOTAL(9,B2:B4)" and [n.cell for n in got.result.differs] == ["B5"]


def test_another_item_with_the_same_value_is_not_the_same_place(tmp_path, qapp):
    stock = lambda names: [["No", "품목", "재고"], *[[i, n, 0] for i, n in enumerate(names, 1)]]
    ref = lambda names: {"재고": stock(names)}
    got = _one(tmp_path, "재고!C3", ref(["가", "나", "다"]), ref(["가", "새", "나", "다"]))
    assert got.formulas() == {} and got.reasons() == {"B2": "other"}
    got = _one(tmp_path, "재고!C3", ref(["가", "나(신)", "다"]), ref(["가", "나", "다"]))      # 이름만 고친 행이다
    assert got.formulas() == {"B2": "=재고!C3"} and not got.result.differs


def test_a_category_that_repeats_is_not_the_name_of_an_item(tmp_path, qapp):
    """분류만 고친 행 — 같은 분류가 다른 행에도 있다고 다른 항목으로 보지 않는다."""
    stock = lambda regions: {"재고": [["No", "지역", "재고"], *[[i, n, 0] for i, n in enumerate(regions, 1)]]}
    got = _one(tmp_path, "재고!C3", stock(["서울", "서울", "부산"]), stock(["서울", "부산", "부산"]))
    assert got.formulas() == {"B2": "=재고!C3"} and not got.result.values


def test_a_lookup_below_the_header_of_a_sheet_that_is_not_saved(tmp_path, qapp):
    got = _one(tmp_path, "VLOOKUP(A2,Ref!$A$2:$B$99,2,0)", {"Ref": [KEY[0], ["K0", 1], *KEY[1:]]}, {"Ref": KEY})
    assert got.formulas() == {"B2": "=VLOOKUP(A2,Ref!$A$2:$B$99,2,0)"}


def test_two_lookups_may_grow_apart(tmp_path, qapp):
    formula = "SUMIF(가!$A$2:$A$7,A2,가!$B$2:$B$7)+SUMIF(나!$A$2:$A$7,A2,나!$B$2:$B$7)"
    got = _one(tmp_path, formula, {"가": _with((7, 2), 31), "나": _with((7, 2), 32)}, {"가": [*KEY, ["K9", 1]], "나": KEY}, jobs=("가", "나"), delete=False)
    assert got.formulas()["B2"] == "=" + re.sub(r"가!(\$.\$)2:(\$.\$)7", r"가!\g<1>2:\g<2>8", formula)


@pytest.mark.parametrize("formula, wanted", [("CEILING(SUM(B2:B7),10)", None), ("SUM( B2:B7 )", "SUM( B2:B4,B6 )")])
def test_a_reordered_range_inside_other_functions(tmp_path, formula, wanted, qapp):
    a, b = [*KEY[:4], ["새", 1], *KEY[4:]], [*KEY]
    if wanted:
        a, b = [*KEY[:3], ["새", 1], KEY[3], ["합계", "=SUM( B2:B5 )"]], [*KEY[:4], ["합계", "=SUM( B2:B4 )"]]
        assert _save(tmp_path, {"S": a}, {"S": b}).formulas()["B5"] == "=" + wanted
    else:
        got = _one(tmp_path, "CEILING(SUM(Ref!B2:B8),10)", {"Ref": a}, {"Ref": b}, jobs=("Ref",))
        assert got.formulas()["B2"] == "=CEILING(SUM(Ref!B2:B8),10)" and not got.result.differs
