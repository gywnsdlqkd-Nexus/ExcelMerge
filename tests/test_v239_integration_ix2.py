# -*- coding: utf-8 -*-
"""v239 합친 뒤의 맞물림 — JSON 의 표 밖 항목과 내용 짝짓기, 3파일의 읽기 안내, 머리글 행이 없는 CSV."""
import json
import time

import openpyxl
import pytest
from PyQt5.QtWidgets import QApplication

from excelmerge import loaders as L
from excelmerge.diff3_engine import compute_diff3
from excelmerge.diff_engine import compute_diff, count_dropped_key_rows, match_columns


@pytest.fixture(autouse=True)
def _fresh():
    L.clear_values_cache()


def _wait(cond, secs=15):
    end = time.time() + secs
    while time.time() < end and not cond():
        QApplication.processEvents()
        time.sleep(0.01)
    assert cond()


def _json(path, obj):
    path.write_text(json.dumps(obj, ensure_ascii=False), encoding="utf-8")
    return str(path)


def _open3(paths):
    from excelmerge.main_window import MainWindow
    win = MainWindow()
    v = win.open_merge3(*paths)
    _wait(lambda: bool(v._matrix) and win.status.currentMessage().startswith("비교 완료"))
    return win, v


def _doc(version, n, **over):
    return {"version": version, "rows": [{"sku": f"S{i}", "ref": f"R{i}", "p": over.get(f"S{i}", i)}
                                         for i in range(n)]}


def test_metadata_survives_a_key_change_in_three_way(qapp, tmp_path):
    """3파일도 키 열을 바꾸면 경로가 그 열로 옮겨지고, 키가 빈 행으로 세지 않는다."""
    win, v = _open3([_json(tmp_path / f"{n}.json", d) for n, d in
                     (("l", _doc(2, 3)), ("b", _doc(1, 3)), ("r", _doc(1, 3, S1=9)))])
    win.status.showMessage("")
    v._on_key_col_changed(1)
    _wait(lambda: win.status.currentMessage().startswith("비교 완료"))
    assert "키가 중복되거나" not in win.status.currentMessage()
    assert [x[1:] for x in v._matrix[-1]] == [("",) * 3, ("$.version",) * 3, ("",) * 3, ("2", "1", "1")]
    win.close()


def test_row_order_never_pairs_metadata_with_a_record(tmp_path):
    """키 없이 행 순서로 비교할 때 레코드 수가 달라도 표 밖의 항목은 경로끼리 맞춘다."""
    a, b = (L.load_json_as_matrix(_json(tmp_path / f"{n}.json", _doc(v, k)))
            for n, v, k in (("a", 1, 2), ("b", 2, 3)))
    m, meta = compute_diff(a, b, -1)
    assert meta == [(0, 0), (1, 1), (2, 2), (None, 3), (3, 4)]
    assert m[-1][0] == ("same", "$.version", "$.version") and m[-1][-1][1:] == ("1", "2")
    m, meta = compute_diff3(a, a, b, -1)
    assert meta == [(0, 0, 0), (1, 1, 1), (2, 2, 2), (None, None, 3), (3, 3, 4)]
    # 엑셀의 마지막 레코드도 경로와 같은 행이 되지 않는다
    sheet = [["sku", "ref", "p"]] + [[f"S{i}", f"R{i}", str(i)] for i in range(3)]
    assert compute_diff(a, sheet, -1)[1] == [(0, 0), (1, 1), (2, 2), (None, 3), (3, None)]


def test_metadata_is_not_a_record_whatever_the_key_is(tmp_path):
    """레코드의 키가 경로와 같은 글자여도, 표 밖의 값 열을 키로 골라도 항목은 항목끼리 짝짓는다."""
    recs = [{"id": "$.version", "n": "x"}, {"id": "k", "n": "y"}, {"id": "k", "n": "z"}]
    a, b = (L.load_json_as_matrix(_json(tmp_path / f"{v}.json", {"version": v, "rows": recs})) for v in (1, 2))
    for key in range(3):
        cm = match_columns(a, b, 0)
        assert compute_diff(a, b, key, 0, cm)[1][-1] == (4, 4)
    assert count_dropped_key_rows(a, b, 0) == 2                       # 'k' 의 둘째 행만(두 파일)
    sheet = [["id", "n"], ["$.version", "x"], ["k", "y"], ["k", "z"]]
    _m, meta = compute_diff(a, sheet, 0, 0, match_columns(a, sheet, 0))
    assert meta[1:] == [(1, 1), (2, 2), (3, 3), (4, None)]


def test_three_way_shows_how_the_files_were_read(qapp, tmp_path, monkeypatch):
    """추정한 인코딩 · 손상된 바이트 · 서로 다른 표 항목을 3파일도 알린다 — 사본의 이름(base.csv)이 아니라 자리로."""
    monkeypatch.setattr(L, "_ansi_code_page", lambda: None)
    text = "id,이름\n1,가나다라마바사\n2,나\n"
    paths = [tmp_path / f"{n}.csv" for n in "lbr"]
    paths[0].write_bytes(text.encode())
    paths[1].write_bytes(text.encode("cp949"))
    paths[2].write_bytes(text.encode() + b"3,\xff\n")
    win, _v = _open3([str(p) for p in paths])
    msg = win.status.currentMessage()
    assert msg.count("인코딩") == 1 and "가운데 파일 인코딩: CP949(추정)" in msg
    assert "⚠ 오른쪽 파일: 손상된 바이트 1개를" in msg
    win.close()
    win, _v = _open3([_json(tmp_path / f"{n}.json", {n: [{"id": 1}], "v": 1}) for n in ("old", "new", "old2")])
    assert "표 항목 이름이 다름: 왼쪽 old, 가운데 new, 오른쪽 old2" in win.status.currentMessage()
    win.close()


def test_a_header_edit_over_a_constant_column_does_not_split_it():
    """값이 늘 같은 플래그 열의 이름(머리글 행이 없는 파일이면 첫 행의 한 칸)을 고친 것은 한 칸의 변경이다."""
    a = [[f"2026-01-0{i}", str(i), "0", "0", str(i * 3)] for i in range(1, 8)]
    b = [list(r) for r in a]
    b[0][2], b[3][4] = "5", "99"
    m, _ = compute_diff(a, b, 0, 0, match_columns(a, b, 0))
    assert [x[1:] for r in m for x in r if x[0] != "same"] == [("0", "5"), ("12", "99")]
    rows = [[f"K{i}", "TRUE", f"n{i}"] for i in range(5)]
    a, b = [["Id", "Enabled", "Name"]] + rows, [["Id", "Active", "Name"]] + rows
    assert match_columns(a, b, 0) == [(0, 0), (1, 1), (2, 2)]
    # 똑같은 두 열의 자리를 맞바꾼 것은 이름을 따른다
    rows = [[f"K{i}", "0", "0"] for i in range(5)]
    assert match_columns([["Id", "X", "Y"]] + rows, [["Id", "Y", "X"]] + rows, 0) == [(0, 0), (1, 2), (2, 1)]


def test_the_encoding_note_stays_when_a_sheet_is_reopened(qapp, tmp_path, monkeypatch):
    from excelmerge.main_window import MainWindow
    monkeypatch.setattr(L, "_ansi_code_page", lambda: None)
    a = tmp_path / "a.csv"
    a.write_bytes("id,이름\n1,가\n2,나\n".encode("cp949"))
    wb = openpyxl.Workbook()
    for ws in (wb.active, wb.create_sheet("S2")):
        for row in (["id", "이름"], [1, "가"], [2, "라"]):
            ws.append(row)
    b = str(tmp_path / "b.xlsx")
    wb.save(b)
    win = MainWindow()
    v = win.open_file_compare(str(a), b)
    v._run_compare()
    done = lambda: "비교 완료" in win.status.currentMessage()
    _wait(done)
    monkeypatch.setattr(v.panel_a.table, "get_selected_cells", lambda: {(2, 1)})
    v._stage_selected("a_to_b")
    for i in (1, 0):
        win.status.showMessage("")
        v.sheet_tabs.setCurrentIndex(i)
        _wait(done)
    assert "병합 준비 셀 1개 유지됨" in win.status.currentMessage()
    assert "a.csv 인코딩: CP949(추정)" in win.status.currentMessage()
    v._staged.clear()
    win.close()
