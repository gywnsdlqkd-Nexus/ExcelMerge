# -*- coding: utf-8 -*-
"""'수식 포함' 저장(v243) — 저장한 파일의 수식을 다시 계산하면 병합한 값이 되거나, 달라질 수 있다고 알린다."""
import os
import re
import sys
import threading
import time
import zipfile

import pytest

import formula_sim as sim
from excelmerge import cell_scan, loaders, merge_notes
from excelmerge import xlsx_writer as xw
from formula_sim import Grid, merge, text, write_book

SEEDS, PARTS = 25, 16


def _shown(raw) -> bool:
    return not {"순환", "#REF!"} & {v for row in Grid(raw).values() for v in row}


@pytest.mark.parametrize("part", range(PARTS))
def test_a_merged_formula_gives_the_merged_value_or_a_notice(tmp_path, part, qapp):
    """무작위 두 표를 저장하고 수식을 하나씩 다시 계산한다(참조한 칸은 저장된 값)."""
    a, b, out = (str(tmp_path / f"{n}.xlsx") for n in ("a", "b", "out"))
    checked = 0
    for seed in range(part * 1000, part * 1000 + SEEDS):
        raw_a, raw_b, choice = sim.random_pair(seed)
        if not (_shown(raw_a) and _shown(raw_b)):
            continue
        write_book(a, {"S": raw_a})
        write_book(b, {"S": raw_b})
        got = merge(a, b, out, **choice)
        if got.result is None:
            continue
        told = {n.cell for n in (*got.result.differs, *got.result.values, *got.result.skipped)}
        kept = Grid([[sim.number(v) for v in row] for row in sim.values(out, "S")])
        found = {sim.at(ref): x for ref, x in sim.formulas(out).items() if ref not in told}
        for r, c in got.places() & found.keys():
            checked += 1
            assert kept.show(r, c, found[r, c]) == text(kept(r, c)), (seed, r, c, found[r, c])
    assert checked > 20


H = ["ID", "품목", "수량", "금액"]


def _save(tmp_path, a, b, **kw):
    paths = [str(tmp_path / f"{n}.xlsx") for n in ("a", "b", "out")]
    write_book(paths[0], a if isinstance(a, dict) else {"S": a})
    write_book(paths[1], b if isinstance(b, dict) else {"S": b})
    return merge(*paths, **kw)


def test_references_follow_the_rows_of_the_target(tmp_path, qapp):
    """받는 파일에 행이 더 있어 아래로 밀린 행 — 수식도 그 행을 가리킨다."""
    a = [H, [1, "가", 2, "=C2*10"], [2, "나", 3, "=C3*11"], [3, "다", 4, "=C4*10"]]
    b = [H, [1, "가", 2, "=C2*10"], [9, "새", 7, "=C3*10"], [2, "나", 3, "=C4*10"], [3, "다", 4, "=C5*10"]]
    got = _save(tmp_path, a, b, delete=False)
    assert got.formulas()["D4"] == "=C4*11" and got.result.kept == 1
    assert not (got.result.values or got.result.differs or got.result.skipped)
    assert sim.values(got.path, "S")[3][3] == "33"


def test_values_only_is_still_the_default(tmp_path, qapp):
    a = [H, [1, "가", 2, "=C2*11"]]
    got = _save(tmp_path, a, [H, [1, "가", 2, "=C2*10"]], with_formulas=False)
    assert got.formulas() == {} and got.result is None and sim.values(got.path, "S")[1][3] == "22"


def test_a_new_row_gets_formulas_of_its_own_row(tmp_path, qapp):
    a = [H, [1, "가", 2, "=C2*10"], [5, "신규", 3, "=C3*10"], [2, "나", 4, "=C4*10"]]
    b = [H, [1, "가", 2, "=C2*10"], [2, "나", 4, "=C3*10"]]
    got = _save(tmp_path, a, b)
    assert got.formulas()["D4"] == "=C4*10" and sim.values(got.path, "S")[3] == ["5", "신규", "3", "30"]


def test_a_total_that_gains_a_row_below_itself_is_written_in_pieces(tmp_path, qapp):
    """새 행은 시트 끝에 붙는다 — 합계가 한 범위로 늘면 자기 자신을 더한다."""
    a = [H, [1, "가", 2, 20], [5, "신규", 3, 30], [2, "나", 4, 40], ["합계", "", "", "=SUM(D2:D4)"]]
    b = [H, [1, "가", 2, 20], [2, "나", 4, 40], ["합계", "", "", "=SUM(D2:D3)"]]
    got = _save(tmp_path, a, b)
    assert got.formulas()["D4"] == "=SUM(D2:D3,D5)" and sim.values(got.path, "S")[3][3] == "90"


def test_the_formula_of_a_missing_column_becomes_a_value(tmp_path, qapp):
    """받는 파일에 없는 열을 더하는 합계 — 받는 파일의 옛 수식도 남기지 않는다(다시 계산하면 옛 합계가 된다)."""
    a = [["ID", "1월", "2월", "3월", "계"], *[[i, i, i, i, f"=SUM(B{i + 1}:D{i + 1})"] for i in range(1, 6)]]
    b = [["ID", "1월", "2월", "계"], *[[i, i, i, f"=SUM(B{i + 1}:C{i + 1})"] for i in range(1, 6)]]
    got = _save(tmp_path, a, b)
    assert got.formulas() == {} and set(got.reasons().values()) == {"col"}
    assert [row[3] for row in sim.values(got.path, "S")[1:]] == ["3", "6", "9", "12", "15"]


def test_a_cell_with_the_same_value_gets_only_the_formula_or_nothing(tmp_path, qapp):
    a = [H, [1, "가", 2, "=C2*10"], [2, "나", 3, "=외부함수(C3)"]]
    b = [H, [1, "가", 2, "=C2+18"], [2, "나", 3, "=C3+27"]]
    paths = [str(tmp_path / f"{n}.xlsx") for n in ("a", "b", "out")]
    write_book(paths[0], {"S": a}, shown={"S": [H, ["1", "가", "2", "20"], ["2", "나", "3", "30"]]})
    write_book(paths[1], {"S": b})
    got = merge(*paths, same_values=True)
    assert got.formulas() == {"D2": "=C2*10", "D3": "=C3+27"}
    assert got.result.kept == 1 and [n.reason for n in got.result.skipped] == ["function"]
    assert got.result.skipped_cells == {"S": {(2, 3)}} and not got.result.values


def test_a_formula_whose_inputs_were_not_merged_is_reported(tmp_path, qapp):
    a = [H, [1, "가", 5, "=C2*10"]]
    b = [H, [1, "가", 2, "=C2*10"]]
    got = _save(tmp_path, a, b, cols={3})
    assert got.formulas()["D2"] == "=C2*10" and [n.cell for n in got.result.differs] == ["D2"]
    assert "결과가 달라질 수 있는 수식: 셀 1개" in merge_notes.formula_result_text(got.result)


def test_no_formula_ends_in_a_circle(tmp_path, qapp):
    """이웃한 칸끼리는 옮겨도 되지만 함께 옮기면 도는 경우 — 저장한 수식 어디에도 순환이 없다."""
    a = [["ID", "X", "Y"], [1, 5, "=B2+1"], [2, 7, "=B3+1"]]
    b = [["ID", "X", "Y"], [1, "=C2-1", 9], [2, 7, "=B3+2"]]
    got = _save(tmp_path, a, b, cols={2})
    assert "C2" not in got.formulas() and got.reasons() == {"C2": "cycle"}
    assert sim.values(got.path, "S")[1] == ["1", "8", "6"]


def test_sheets_saved_together_point_at_the_moved_rows(tmp_path, qapp):
    """다른 시트를 가리키는 수식 — 그 시트에서 행이 지워지고 밀린 뒤의 자리로 쓴다. 저장하는 순서와 관계없다."""
    price = lambda extra: [["ID", "단가"], *extra, [1, 100], [2, 200]]
    a = {"S": [["ID", "금액"], [1, "=단가표!B2*2"], [2, "=단가표!B3*2"]], "단가표": [["ID", "단가"], [1, 110], [2, 200]]}
    b = {"S": [["ID", "금액"], [1, 0], [2, 0]], "단가표": price([[7, 700]])}
    shown = {"S": [["ID", "금액"], ["1", "220"], ["2", "400"]]}
    for order in (("S", "단가표"), ("단가표", "S")):
        paths = [str(tmp_path / f"{n}{order[0]}.xlsx") for n in ("a", "b", "out")]
        write_book(paths[0], a, shown=shown)
        write_book(paths[1], b)
        got = merge(*paths, sheet=order[0], jobs=order[1:])
        assert got.formulas("S") == {"B2": "=단가표!B2*2", "B3": "=단가표!B3*2"}
        assert not got.result.differs


def test_a_sheet_that_is_not_saved_keeps_the_address_only_when_it_is_the_same_place(tmp_path, qapp):
    a = {"S": [["ID", "금액"], [1, "=단가표!B2*2"], [2, "=단가표!B3*2"]], "단가표": [["ID", "단가"], [1, 110], [2, 200]]}
    b = {"S": [["ID", "금액"], [1, 0], [2, 0]], "단가표": [["ID", "단가"], [1, 100], [9, 900], [2, 200]]}
    paths = [str(tmp_path / f"{n}.xlsx") for n in ("a", "b", "out")]
    write_book(paths[0], a, shown={"S": [["ID", "금액"], ["1", "220"], ["2", "400"]]})
    write_book(paths[1], b)
    got = merge(*paths)
    assert got.formulas("S") == {"B2": "=단가표!B2*2"} and got.reasons() == {"B3": "other"}
    assert [n.cell for n in got.result.differs] == ["B2"]        # 같은 항목이지만 단가가 다르다


def test_a_formula_without_a_saved_result_that_cannot_move_is_asked_about(tmp_path, qapp):
    """빈 셀이 되기 전에 묻는다. 수식으로 옮길 수 있으면 묻지 않는다."""
    paths = [str(tmp_path / f"{n}.xlsx") for n in ("a", "b", "out")]
    drop = lambda _name, xml: re.sub(r"(</f>)<v>[^<]*</v>", r"\1", xml)
    write_book(paths[0], {"S": [H, [1, "가", 2, "=C2*10"], [2, "나", 3, "=외부함수(C3)"]]}, edit=drop,
               shown={"S": [H, ["1", "가", "2", "20"], ["2", "나", "3", "30"]]})
    write_book(paths[1], {"S": [H, [1, "가", 2, 5], [2, "나", 3, 6]]})
    before = open(paths[1], "rb").read()
    got = merge(*paths, allow=False)
    assert got.worker.asked[0].blank == ["S!D3"] and open(paths[2], "rb").read() == before
    got = merge(*paths)
    assert got.formulas() == {"D2": "=C2*10"} and sim.values(paths[2], "S")[2][3:] in ([], [""])


def test_a_blank_row_of_the_source_stays_when_rows_are_added_below(tmp_path, qapp):
    """키 없는 비교에서 가운데 빈 행을 병합하면 새 행이 그 자리를 채워 저장 검증이 막았다(v242)."""
    a = [["품목", "값"], ["가", 1], [], ["나", 2], ["다", 3]]
    b = [["품목", "값"], ["가", 1], ["나", 2]]
    for on in (False, True):
        got = _save(tmp_path, a, b, key=-1, head=0, with_formulas=on)
        assert sim.values(got.path, "S") == [["품목", "값"], ["가", "1"], ["", ""], ["나", "2"], ["다", "3"]]


def test_text_that_looks_like_a_formula_stays_text(tmp_path, qapp):
    """수식 칸만 수식이 된다 — '=1+1' 이라고 적힌 글자는 글자다."""
    raw = [["ID", "V"], [1, "글자"]]
    paths = [str(tmp_path / f"{n}.xlsx") for n in ("a", "b", "out")]
    write_book(paths[0], {"S": raw}, edit=lambda _n, xml: xml.replace("글자", "=1+1"))
    write_book(paths[1], {"S": raw})
    got = merge(*paths)
    assert got.formulas() == {} and sim.values(got.path, "S")[1][1] == "=1+1"


def _rewrite(path, *pairs) -> str:
    """ZIP 안의 XML 마다 글자를 바꾼다 — 다른 프로그램이 쓴 모양의 파일."""
    with zipfile.ZipFile(path) as z:
        parts = [(i, z.read(i)) for i in z.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for item, data in parts:
            for old, new in pairs:
                data = re.sub(old, new, data)
            z.writestr(item, data)
    return path


@pytest.mark.skipif(sys.platform != "win32", reason="파일 잠금은 Windows 의 동작이다")
def test_a_working_copy_in_use_is_waited_for(tmp_path, qapp, monkeypatch):
    """백신 등이 작업 사본을 잠깐 읽고 있으면 기다렸다 바꾼다 — 값 저장과 같다."""
    real, held = xw._verify_saved, []

    def verify(tmp, *args, **kw):
        real(tmp, *args, **kw)
        if tmp.endswith("_formula"):
            work = next(str(tmp_path / n) for n in os.listdir(tmp_path) if n.endswith(".em_sheets"))
            f = open(work, "rb")                          # 삭제는 공유하지 않는다
            held.append(work)
            threading.Thread(target=lambda: (time.sleep(0.4), f.close())).start()
    monkeypatch.setattr(xw, "_verify_saved", verify)
    got = _save(tmp_path, [H, [1, "가", 2, "=C2*11"]], [H, [1, "가", 2, "=C2*10"]])
    assert held and got.formulas() == {"D2": "=C2*11"}
    assert not [n for n in os.listdir(tmp_path) if n.startswith("~em")]


@pytest.mark.parametrize("same", (False, True))
@pytest.mark.parametrize("error", ("#CALC!", "#SPILL!", "#N/A"))
def test_a_new_error_as_the_saved_result_does_not_stop_the_save(tmp_path, qapp, error, same):
    """새 오류는 저장할 수 없어 결과를 비운다(vm 없이 적으면 Excel 이 파일을 열지 못한다) — 검증도 그렇게 본다."""
    a = [H, [1, "가", 2, "=C2*10"], [2, "나", 3, "=C3*11"]]
    b = [H, [1, "가", 2, "=C2*10" if same else 5], [2, "나", 3, "=C3*10"]]
    paths = [str(tmp_path / f"{n}.xlsx") for n in ("a", "b", "out")]
    write_book(paths[0], {"S": a}, shown={"S": [H, ["1", "가", "2", error], ["2", "나", "3", "33"]]})
    write_book(paths[1], {"S": b})
    got = merge(*paths)
    assert got.formulas() == {"D2": "=C2*10", "D3": "=C3*11"}
    assert sim.values(got.path, "S")[1][3] == (error if error == "#N/A" else "")
    assert sim.values(got.path, "S")[2][3] == "33"


def test_a_line_break_in_the_result_survives_when_the_kept_formula_becomes_a_value(tmp_path, qapp):
    """같은 수식이라 결과만 바꿔 두었다가 순환이 되어 값으로 쓴다 — CR 이 _x000D_ 라는 글자로 바뀌지 않는다."""
    head = ["ID", "V", "F", "G"]
    paths = [str(tmp_path / f"{n}.xlsx") for n in ("a", "b", "out")]
    write_book(paths[0], {"S": [head, [1, 5, "=D2&B2", "k"]]}, shown={"S": [head, ["1", "5", "a_x000D_\nb", "k"]]})
    write_book(paths[1], {"S": [head, [1, 7, "=D2&B2", "=C2&1"]]}, shown={"S": [head, ["1", "7", "z", "zz"]]})
    got = merge(*paths, cols={1, 2})
    assert got.reasons() == {"C2": "cycle"} and loaders.load_values_any(paths[2], None, "S")[1][2] == "a\r\nb"


def test_a_strict_open_xml_source_is_read_like_any_other(tmp_path, qapp):
    """Excel 의 '엄격한 Open XML 스프레드시트' — 이름공간만 다르다. 다른 시트 · 이름을 쓰는 수식도 옮긴다."""
    a = {"S": [["ID", "금액"], [1, "=단가표!B2*2"], [2, "=환율*2"]], "단가표": [["ID", "단가"], [1, 110], [2, 200]]}
    b = {"S": [["ID", "금액"], [1, 0], [2, 0]], "단가표": a["단가표"]}
    paths = [str(tmp_path / f"{n}.xlsx") for n in ("a", "b", "out")]
    names = [("환율", "단가표!$B$3")]
    write_book(paths[0], a, names=names, shown={"S": [["ID", "금액"], ["1", "220"], ["2", "400"]]})
    write_book(paths[1], b, names=names)
    _rewrite(paths[0], (rb"http://schemas\.openxmlformats\.org/spreadsheetml/2006/main", b"http://purl.oclc.org/ooxml/spreadsheetml/main"),
             (rb"http://schemas\.openxmlformats\.org/officeDocument/2006/relationships", b"http://purl.oclc.org/ooxml/officeDocument/relationships"))
    got = merge(*paths)
    assert got.formulas("S") == {"B2": "=단가표!B2*2", "B3": "=환율*2"} and not (got.result.values or got.result.differs)


def test_formula_cells_are_found_in_files_with_a_namespace_prefix(tmp_path):
    """<x:c><x:f> 로 쓴 파일 — 수식 셀을 못 찾으면 수식째 저장하고도 '값으로 대체' 라고 센다."""
    path = write_book(str(tmp_path / "a.xlsx"), {"S": [H, [1, "<가&나>", 2, "=C2*10"], [2, "나", "=1+2", 5]]})
    plain = loaders.load_formula_flags_any(path, "S")
    _rewrite(path, (rb"<(/?)(?=(worksheet|sheetData|row|c|f|v|is|t)[ >/])", rb"<\1x:"), (rb"xmlns=(\"[^\"]*spreadsheetml/2006/main\")", rb"xmlns=\1 xmlns:x=\1"))
    assert b"<x:f>" in zipfile.ZipFile(path).read("xl/worksheets/sheet1.xml")
    assert plain and loaders.load_formula_flags_any(path, "S") == plain


def test_nothing_is_left_beside_the_file(tmp_path, qapp):
    before = set(os.listdir(tmp_path))
    _save(tmp_path, [H, [1, "가", 2, "=C2*11"]], [H, [1, "가", 2, "=C2*10"]])
    assert set(os.listdir(tmp_path)) - before == {"a.xlsx", "b.xlsx", "out.xlsx"}
