# -*- coding: utf-8 -*-
"""v240 — CSV 의 구분자를 알아본다(세미콜론 · 탭 · 첫 줄의 'sep=').

1) 읽기   2) 쉼표 파일은 전과 같다   3) 함께 비교하는 파일에 맞추기   4) 비교 · 폴더   5) 화면 · 저장
"""
import csv
import io
import json
import os
import random
import time

import openpyxl
import pytest

from excelmerge import folder_compare as FC
from excelmerge import loaders as L
from excelmerge.diff_engine import compute_diff, match_columns
from excelmerge.diff3_engine import compute_diff3

PRICES = "ID;Name;Preis\r\n1;Apfel;1,5\r\n2;Birne;2,25\r\n3;Kiwi;3\r\n"
PRICE_ROWS = [["ID", "Name", "Preis"], ["1", "Apfel", "1,5"], ["2", "Birne", "2,25"], ["3", "Kiwi", "3"]]
PAIRS = ["Lyon;red", "Osaka;blue", "서울;green", "Lima;white"]      # 값에 ';' 가 하나씩 든 1열 목록


@pytest.fixture(autouse=True)
def _fresh():
    L.clear_values_cache()
    FC._pair_equal_cache.clear()


def _w(path, data):
    path.parent.mkdir(exist_ok=True)
    path.write_bytes(data if isinstance(data, bytes) else data.encode("utf-8"))
    return str(path)


def _book(path, rows):
    wb = openpyxl.Workbook()
    for r in rows:
        wb.active.append(r)
    wb.save(path)
    return str(path)


def _dump(rows, delim, quoting=csv.QUOTE_MINIMAL):
    out = io.StringIO(newline="")
    csv.writer(out, delimiter=delim, quoting=quoting).writerows(rows)
    return out.getvalue()


def _as_before(text, delim=","):
    """구분자를 확장자로만 정하던 때의 표."""
    rows = list(csv.reader(io.StringIO(text, newline=""), delimiter=delim))
    width = max(map(len, rows), default=0)
    return [r + [""] * (width - len(r)) for r in rows]


def _aligned(*paths):
    return L.align_tables(paths, [L.load_values_any(p) for p in paths])


def _changed(*paths):
    """바뀐 셀 수(머리글로 열을 맞추고 첫 열을 키로 쓴다)."""
    tables = _aligned(*paths)
    if len(tables) == 3:
        matrix = compute_diff3(*tables)[0]
    else:
        matrix = compute_diff(*tables, 0, 0, match_columns(*tables, 0))[0]
    return sum(cell[0] != "same" for row in matrix for cell in row)


# ── 1. 읽기 ───────────────────────────────────────────────────────────────────

@pytest.mark.parametrize("text,delim,rows", [
    (PRICES, ";", PRICE_ROWS),
    ('id;note\n1;"a;b\nc"\n2;x\n', ";", [["id", "note"], ["1", "a;b\nc"], ["2", "x"]]),
    ("id;note\n1;late, see mail, or call\n2;ok\n", ";",
     [["id", "note"], ["1", "late, see mail, or call"], ["2", "ok"]]),
    ("id;Name, first\n1;Ana\n2;Bo\n", ";", [["id", "Name, first"], ["1", "Ana"], ["2", "Bo"]]),
    ("id\tcity\n1\t서울\n2\tLyon\n", "\t", [["id", "city"], ["1", "서울"], ["2", "Lyon"]]),
])
def test_the_delimiter_is_found_from_the_content(tmp_path, text, delim, rows):
    m = L.load_csv_as_matrix(_w(tmp_path / "a.csv", text))
    assert m == rows and (m.delim, m.guessed) == (delim, True)


@pytest.mark.parametrize("enc", ["utf-8-sig", "utf-16", "cp949"])
def test_a_tab_separated_csv_in_other_encodings(tmp_path, enc):
    m = L.load_csv_as_matrix(_w(tmp_path / "a.csv", "번호\t도시\r\n1\t서울\r\n2\t부산\r\n".encode(enc)))
    assert m == [["번호", "도시"], ["1", "서울"], ["2", "부산"]]


@pytest.mark.parametrize("line,delim", [
    ("sep=;", ";"), ("sep=,", ","), ("sep=|", "|"), ("sep=\t", "\t"), ("SEP=;", ";"), ('"sep=;"', ";")])
@pytest.mark.parametrize("eol", ["\r\n", "\n", "\r"])
@pytest.mark.parametrize("name", ["a.csv", "a.tsv"])
def test_a_sep_line_decides_and_is_not_shown(tmp_path, line, delim, eol, name):
    text = eol.join([line, delim.join(["id", "v"]), delim.join(["1", "x"]), ""])
    m = L.load_csv_as_matrix(_w(tmp_path / name, text.encode("utf-8-sig")))
    assert m == [["id", "v"], ["1", "x"]] and (m.delim, m.guessed) == (delim, False)


def test_only_a_whole_sep_line_counts(tmp_path):
    assert L.load_csv_as_matrix(_w(tmp_path / "a.csv", "sep=;")) == []
    for text in ("sep=a\n1\n", "sep=;x\n1\n", "sep=1,2\n3,4\n"):
        assert L.load_csv_as_matrix(_w(tmp_path / "a.csv", text)) == _as_before(text)


def test_the_choice_survives_the_values_cache_and_follows_the_file(tmp_path):
    a = _w(tmp_path / "a.csv", PRICES)
    L.load_values_any(a)
    assert L.load_values_any(a).delim == ";"
    _w(tmp_path / "a.csv", PRICES.replace(",", ".").replace(";", ","))
    os.utime(a, (time.time() + 5,) * 2)
    assert L.load_values_any(a).delim == ","


def test_a_file_the_guess_cannot_read_falls_back_to_commas(tmp_path):
    """따옴표가 앞부분 뒤에서 닫히지 않아 한 셀이 csv 의 한도를 넘는다 — 전에는 쉼표로 열리던 파일이다."""
    text = "id;v\n" + "1;x\n" * 20000 + '2;"y\n' + "3;z\n" * 40000
    m = L.load_csv_as_matrix(_w(tmp_path / "a.csv", text))
    assert m == _as_before(text) and (m.delim, m.guessed) == (",", False)


@pytest.mark.parametrize("extra", range(0, 14, 3))
def test_a_row_cut_at_the_end_of_the_sample_does_not_matter(tmp_path, extra):
    row = '1;"two\nlines";3,5\n'
    text = "id;text;n\n" + "9;" + "x" * extra + ";1\n" + row * 5000
    assert len(text) > L._CSV_SNIFF_CHARS
    assert L.load_csv_as_matrix(_w(tmp_path / "a.csv", text)).delim == ";"


# ── 2. 전과 같아야 하는 파일 ──────────────────────────────────────────────────

@pytest.mark.parametrize("text", [
    "id,tags\n1,a;b;c\n2,d;e\n3,\n",
    "id,style\n1,color:red;\n2,color:blue;\n",
    "k;a,1\nm;b,2\nn;c,3\n",
    "id,note\n1,a;b\n2,c,d;e\n3\n",
    "Report; May\nid,n\n1,2\n3,4\n",
    "Name\nLyon\nOsaka\n",
    "a;\nb;\nc;\n",
    "1,5\n2,25\n3,75\n",
    "id;name;price\n",
    "id;a;b\n1;x\n2;y;z;w\n",
    "", "\n\n",
])
def test_unclear_and_comma_files_read_as_before(tmp_path, text):
    m = L.load_csv_as_matrix(_w(tmp_path / "a.csv", text))
    assert m == _as_before(text) and m.delim == "," and not m.guessed


def test_a_tsv_is_always_tab_separated(tmp_path):
    text = "a;b,c\n1;2,3\n4;5,6\n"
    assert L.load_csv_as_matrix(_w(tmp_path / "a.tsv", text)) == _as_before(text, "\t")


def test_random_comma_files_with_a_header_never_change(tmp_path):
    rnd = random.Random(240)
    words = ["a", "b c", "x;y", "a; b; c", "1,5", "12", "", "p\tq", 'q"t', "line1\nline2", "col:red;", "é", "가나"]
    for _ in range(2000):
        width = rnd.randint(1, 6)
        rows = [[rnd.choice(["ID", "Name", "Qty"]) + str(c) for c in range(width)]]
        rows += [[rnd.choice(words) for _ in range(rnd.choice([width, width, rnd.randint(1, width)]))]
                 for _ in range(rnd.randint(0, 10))]
        text = _dump(rows, ",", rnd.choice([csv.QUOTE_MINIMAL, csv.QUOTE_ALL]))
        assert L._guess_delimiter(text)[0] == ",", text


# ── 3. 함께 비교하는 파일에 맞추기 ────────────────────────────────────────────

@pytest.mark.parametrize("other", [
    "ID;Name;Preis\r\n",                                                    # 머리글만
    "ID;Name;Preis\r\n1;Apfel;1,5\r\n2;Birne\r\n3;Kiwi;3\r\n",              # 한 행이 짧다
    "ID;Name;Preis;Ort\r\n1;Apfel;1,5;Bonn\r\n2;Birne;2,2;Kiel\r\n3;Kiwi\r\n",
    "1;Apfel;1,5\r\n2;Birne;2,25\r\n3;Kiwi\r\n",                            # 첫 행이 없다
])
def test_an_unclear_csv_follows_the_clear_one(tmp_path, other):
    a, b = _w(tmp_path / "a.csv", PRICES), _w(tmp_path / "b.csv", other)
    assert L.load_values_any(b).delim == ","
    assert [t.delim for t in _aligned(a, b)] == [";", ";"] == [t.delim for t in _aligned(b, a)]
    assert [t.delim for t in _aligned(b, a, b)] == [";"] * 3


def test_an_unrelated_csv_is_left_alone(tmp_path):
    a, b = _w(tmp_path / "a.csv", PRICES), _w(tmp_path / "b.csv", "city,x;y\nLyon,1,2\nOsaka\n")
    assert [t.delim for t in _aligned(a, b)] == [";", ","]


def _list_files(tmp_path):
    """같은 1열 목록 — 세미콜론으로 나뉜 표처럼 보이는 CSV 와, 값을 그대로 둔 다른 형식들."""
    rows = [[v] for v in PAIRS]
    return _w(tmp_path / "list.csv", _dump(rows, ",")), {
        "xlsx": _book(tmp_path / "list.xlsx", rows),
        "quoted.csv": _w(tmp_path / "quoted.csv", _dump(rows, ",", csv.QUOTE_ALL)),
        "tsv": _w(tmp_path / "list.tsv", _dump(rows, "\t", csv.QUOTE_ALL)),
    }


@pytest.mark.parametrize("kind", ["xlsx", "quoted.csv", "tsv"])
def test_a_one_column_list_is_not_split_against_the_same_list(tmp_path, kind):
    """값이 'a;b' 꼴인 1열 목록을 다른 형식의 같은 목록과 비교하면 바뀐 셀이 없다."""
    a, others = _list_files(tmp_path)
    b = others[kind]
    assert L.load_values_any(a).delim == ";"                       # 파일 하나만 보면 표로 보인다
    assert _changed(a, b) == 0 == _changed(b, a)
    for trio in ((a, b, b), (b, a, b), (b, b, a), (a, a, b), (a, b, a)):
        assert _changed(*trio) == 0, trio
    assert [len(t[0]) for t in _aligned(a, b)] == [1, 1]
    assert L.delimiter_note(*_aligned(a, b)) == ""


def test_a_one_column_list_against_json(tmp_path):
    a = _w(tmp_path / "a.csv", _dump([["Route;Color"]] + [[v] for v in PAIRS], ","))
    b = _w(tmp_path / "b.json", json.dumps([{"Route;Color": v} for v in PAIRS]))
    assert _changed(a, b) == 0 == _changed(b, a)


def test_an_edited_list_still_lines_up(tmp_path):
    a, _others = _list_files(tmp_path)
    b = _book(tmp_path / "b.xlsx", [["Quito;grey"]] + [[v, n] for n, v in enumerate(PAIRS[1:])])
    assert [len(t[0]) for t in _aligned(a, b)] == [1, 2]           # 행이 바뀌고 열이 늘어도 나누지 않는다


def test_a_real_table_is_still_split_against_other_formats(tmp_path):
    a = _w(tmp_path / "a.csv", PRICES)
    for b in (_book(tmp_path / "b.xlsx", PRICE_ROWS), _w(tmp_path / "b.csv", _dump(PRICE_ROWS, ",")),
              _w(tmp_path / "b.json", json.dumps([dict(zip(PRICE_ROWS[0], r)) for r in PRICE_ROWS[1:]]))):
        assert _changed(a, b) == 0 == _changed(b, a)
        assert _changed(b, a, b) == 0


def test_two_lists_that_both_look_split_stay_split(tmp_path):
    """두 파일이 똑같이 나뉘면 바뀐 자리도 같다 — 상태바의 '(추정)' 으로 알 수 있다."""
    a = _w(tmp_path / "a.csv", "\n".join(PAIRS))
    b = _w(tmp_path / "b.csv", "\n".join(PAIRS).replace("Lima;white", "Lima;black"))
    assert _changed(a, b) == 1
    assert L.delimiter_note(*_aligned(a, b)) == "구분자: 세미콜론(추정)"


def test_a_comma_file_with_one_semicolon_in_every_row_cannot_be_told_apart(tmp_path):
    """알아보지 못하는 경우: 'k;a,1' 은 머리글 없는 소수점 쉼표 파일('1;1,5')과 모양이 같다.

    혼자서는 쉼표로 읽지만, 한 행이 짧은 사본이 세미콜론으로 보이면 함께 세미콜론으로 읽는다.
    바뀐 셀 수는 같고 상태바에 '(추정)' 이 보인다."""
    for n, head in enumerate(("", "ID;Alias,Qty\n")):
        a = _w(tmp_path / f"{n}a.csv", head + "k;a,1\nm;b,2\nn;c,3\n")
        b = _w(tmp_path / f"{n}b.csv", head + "k;a,1\nm;b\nn;c,3\n")
        assert L.load_values_any(a).delim == ","
        ta, tb = _aligned(a, b)
        assert ["k", "a,1"] in ta and ["k", "a,1"] in tb
        assert L.delimiter_note(ta, tb) == "구분자: 세미콜론(추정)"
        assert _changed(a, b) == 1


def test_all_guessed_files_return_to_commas_together(tmp_path):
    """3파일에서 하나라도 목록으로 밝혀지면 같은 구분자로 고른 나머지도 목록이다."""
    a, others = _list_files(tmp_path)
    b = _w(tmp_path / "b.csv", "Quito;grey\nCusco;pink\nLeón;cyan\n")     # 엑셀과 겹치는 값이 없다
    for trio in ((a, b, others["xlsx"]), (b, others["xlsx"], a)):
        assert {len(r) for t in _aligned(*trio) for r in t} == {1}


def test_random_edits_never_leave_the_two_files_apart(tmp_path):
    rnd = random.Random(7)
    words = ["a", "b c", "12", "1,5", "2,25", "3", "", "a, b, c", "가"]
    for n in range(300):
        delim, width = rnd.choice(";\t"), rnd.randint(2, 6)
        rows = [[f"col{c}" for c in range(width)]]
        rows += [[rnd.choice(words) for _ in range(width)] for _ in range(rnd.randint(1, 10))]
        new, i = [r[:] for r in rows], rnd.randrange(len(rows))
        op = rnd.randrange(5)
        if op == 0:
            new[i][rnd.randrange(width)] = rnd.choice(words)
        elif op == 1:
            new.append(rows[i])
        elif op == 2:
            del new[i]
        elif op == 3:
            new = [r + ["z"] for r in new]
        else:
            new[i] = new[i][:1]
        a = _w(tmp_path / f"{n}a.csv", _dump(rows, delim))
        b = _w(tmp_path / f"{n}b.csv", _dump(new, delim))
        ta, tb = _aligned(a, b)
        assert ta.delim == tb.delim, (rows, new)


# ── 4. 비교 결과 · 폴더 · 안내 ────────────────────────────────────────────────

def test_only_the_edited_cells_are_reported(tmp_path):
    a = _w(tmp_path / "a.csv", PRICES)
    assert _changed(a, _w(tmp_path / "b.csv", PRICES.replace("Birne", "Pear"))) == 1
    edited = [r[:] for r in PRICE_ROWS]
    edited[3][1] = "Limes"
    assert _changed(a, _w(tmp_path / "c.csv", _dump(edited, ","))) == 1
    assert _changed(_w(tmp_path / "t.csv", _dump(PRICE_ROWS, "\t")),
                    _w(tmp_path / "t.tsv", _dump(PRICE_ROWS, "\t"))) == 0


def test_the_note_names_the_delimiters(tmp_path):
    semi, comma, sep, tsv, caret = (L.load_csv_as_matrix(_w(tmp_path / name, text)) for name, text in (
        ("s.csv", PRICES), ("c.csv", _dump(PRICE_ROWS, ",")), ("p.csv", "sep=;\r\n" + PRICES),
        ("t.tsv", _dump(PRICE_ROWS, "\t")), ("k.csv", "sep=^\n1^2\n")))
    note = L.delimiter_note
    assert note(comma, comma) == note(tsv, tsv) == note(comma, tsv) == note([], PRICE_ROWS) == ""
    assert note(semi, semi) == note(sep, semi) == note(PRICE_ROWS, semi) == "구분자: 세미콜론(추정)"
    assert note(sep, sep) == "구분자: 세미콜론" and note(caret, []) == "구분자: '^'"
    assert note(semi, comma) == "구분자가 다름: A 세미콜론(추정), B 쉼표"
    assert (note(semi, semi, comma, names=["왼쪽", "가운데", "오른쪽"])
            == "구분자가 다름: 왼쪽 세미콜론(추정), 가운데 세미콜론(추정), 오른쪽 쉼표")
    assert note([], semi, semi, names=["왼쪽", "가운데", "오른쪽"]) == "구분자: 세미콜론(추정)"


@pytest.mark.parametrize("deep", [True, False])
def test_folder_status(tmp_path, deep):
    listed = [[v] for v in PAIRS]
    for name, a, b in (
            ("delim.csv", PRICES, _dump(PRICE_ROWS, ",")),
            ("sep.csv", PRICES, "sep=;\r\n" + PRICES),
            ("eol.csv", PRICES, PRICES.replace("\r\n", "\n")),
            ("quoted_list.csv", _dump(listed, ","), _dump(listed, ",", csv.QUOTE_ALL)),
            ("damaged.csv", "id;v\n1;가나\n2;".encode() + b"\xec\x9d\n", "id;v\n1;가나\n2;".encode() + b"\xec\x9e\n")):
        _w(tmp_path / "a" / name, a)
        _w(tmp_path / "b" / name, b)
    entries = FC.compare_folders(str(tmp_path / "a"), str(tmp_path / "b"), deep=deep)
    if not deep:
        for i in FC.refine_modified(entries):
            entries[i].status = FC.SAME
    assert {e.rel_path: e.status for e in entries} == {
        "delim.csv": "modified", "sep.csv": "same", "eol.csv": "same", "quoted_list.csv": "same",
        "damaged.csv": "modified"}


# ── 5. 화면 · 저장 ────────────────────────────────────────────────────────────

def _wait(cond, secs=20):
    from PyQt5.QtWidgets import QApplication
    end = time.time() + secs
    while time.time() < end and not cond():
        QApplication.processEvents()
        time.sleep(0.005)
    assert cond()


@pytest.fixture
def win(qapp):
    from excelmerge.main_window import MainWindow
    w = MainWindow()
    yield w
    w.close()
    w.deleteLater()
    qapp.processEvents()


def _items(view):
    return [s.strip() for s in view.status.currentMessage().split("  |")]


def _done(view):
    _wait(lambda: "비교 완료" in view.status.currentMessage())
    return _items(view)


def test_two_files_on_screen_and_after_refresh(tmp_path, win):
    a, b = _w(tmp_path / "a.csv", PRICES), _w(tmp_path / "b.csv", PRICES.replace("2,25", "2,3"))
    v = win.open_file_compare(a, b)
    assert _done(v).count("구분자: 세미콜론(추정)") == 1
    assert v._raw_data["b"][2] == ["2", "Birne", "2,3"]
    for text, note in ((PRICES.replace("2;Birne;2,25", "2;Birne"), "구분자: 세미콜론(추정)"),
                       (_dump(PRICE_ROWS, ","), "구분자가 다름: A 세미콜론(추정), B 쉼표")):
        _w(tmp_path / "b.csv", text)
        L.clear_values_cache()
        v.status.showMessage("")
        v._run_refresh()
        assert note in _done(v)


def test_the_delimiter_comes_before_the_encoding(tmp_path, win):
    a = _w(tmp_path / "a.csv", "번호;도시\n1;서울\n2;부산\n".encode("cp949"))
    items = _done(win.open_file_compare(a, _w(tmp_path / "b.csv", "번호;도시\n1;서울\n2;대구\n")))
    assert items.index("구분자: 세미콜론(추정)") < items.index("a.csv 인코딩: CP949(추정)")


def test_comma_files_and_lists_show_no_note(tmp_path, win):
    a, others = _list_files(tmp_path)
    for pair in ((a, others["xlsx"]), (others["xlsx"], a)):
        v = win.open_file_compare(*pair)
        assert "구분자" not in " ".join(_done(v))
        assert len(v._diff_matrix) == len(PAIRS) and all(len(r) == 1 for r in v._diff_matrix)
        assert all(c[0] == "same" for r in v._diff_matrix for c in r)


def test_three_files_on_screen(tmp_path, win):
    v = win.open_merge3(_w(tmp_path / "l.csv", PRICES), _w(tmp_path / "m.csv", PRICES),
                        _w(tmp_path / "r.csv", _dump(PRICE_ROWS, ",")))
    assert "구분자가 다름: 왼쪽 세미콜론(추정), 가운데 세미콜론(추정), 오른쪽 쉼표" in _done(v)
    assert all(c[0] == "same" for r in v._matrix for c in r)


def test_three_files_with_one_csv_list(tmp_path, win):
    a, others = _list_files(tmp_path)
    x = others["xlsx"]
    for trio in ((a, x, x), (x, x, a)):
        v = win.open_merge3(*trio)
        assert "구분자" not in " ".join(_done(v))
        assert all(c[0] == "same" for r in v._matrix for c in r) and len(v._matrix[0]) == 1


def test_merging_a_semicolon_csv_into_excel_keeps_each_value_in_its_column(tmp_path, win):
    from excelmerge.constants import DIR_A2B
    from excelmerge.merge_build import build_side_patches
    from excelmerge.xlsx_writer import _write_patches_to_file
    a = _w(tmp_path / "a.csv", "ID;Name;Preis;Qty\r\n1;Apfel;1,5;10\r\n2;Birne;2,25;2\r\n")
    b = _book(tmp_path / "b.xlsx", [["ID", "Name", "Preis", "Qty"], [1, "Apfel", 1.5, 1], [2, "Pear", 2.25, 2]])
    v = win.open_file_compare(a, b)
    _done(v)
    m = v._diff_matrix
    staged = {(r, c): DIR_A2B for r, row in enumerate(m) for c, cell in enumerate(row) if cell[0] != "same"}
    patches, inserts, styles = build_side_patches(DIR_A2B, m, v._diff_row_meta, staged, v._diff_col_meta)
    out = str(tmp_path / "out.xlsx")
    _write_patches_to_file(b, patches, inserts, src_path=a, patch_style_src=styles, out_path=out)
    assert [list(r) for r in openpyxl.load_workbook(out).active.values] == [
        ["ID", "Name", "Preis", "Qty"], [1, "Apfel", "1,5", 10], [2, "Birne", "2,25", 2]]
