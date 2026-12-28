# -*- coding: utf-8 -*-
"""v240 상태바 전체 문구 — 요약 · ⚠ 안내 · 값 외 차이 · 머리글 · 제외 열 · 구분자 · 인코딩 · 크기 · 사용법이 함께 있을 때의
순서와 글자(2파일 · 3파일), 읽기 실패와 탭. 합성 데이터만 쓴다."""
from excelmerge import value_notes
from test_v240_nav import _done, _open, _open3, _wait, win  # noqa: F401  win 은 fixture

USAGE = "셀 선택 후 우클릭 → 병합 준비 → 저장"
HOTELS = [["Zimmer", "Ort", "Preis"], *[[f"Z{i}", "Bern", 100 + i] for i in range(1, 6)]]
NOTE = "값 외 차이: 수식 1,204개 · 값 종류 2개 · 행 순서 3개 · 시트 순서 · 매크로"


def _parts(v):
    return v.status.currentMessage().split("  | ")


def _write(path, text, encoding="utf-8"):
    path.write_bytes(text.encode(encoding))
    return str(path)


def _late(v, text):
    """뒤에서 확인한 값 외 차이가 도착했다."""
    v._value_note = "  | " + text
    v._redraw_status()


def _refresh(v):
    v.status.showMessage("")
    v._run_refresh()
    assert _wait(_done(v))


def test_value_notes_use_the_same_number_format():
    assert value_notes.summary_text(1204, 2, (3,), (True,), (True,)) == NOTE
    assert (value_notes.summary_text(4, 0, (3000, 1), (False, False), (True, False), names=("왼쪽", "오른쪽"))
            == "값 외 차이: 수식 4개 · 행 순서(왼쪽 3,000개, 오른쪽 1개) · 매크로(왼쪽)")


def test_two_files_with_every_note(win, tmp_path):  # noqa: F811
    a = [["Hotelliste"], [], *HOTELS, ["Z1", "Genf", 90]]             # 제목 줄과 겹치는 키
    b = [r[:] for r in a]
    b[4][1], b[5][2] = "Basel", 555
    b.append(["Z9", "Chur", 70])
    v = _open(win, tmp_path, a, b)
    v._on_columns_exclude_set([2], True)
    assert _parts(v) == ["비교 제외 열: C", "수정된 셀 1개 · 새 행 1개"]
    _refresh(v)
    _late(v, NOTE)
    assert _parts(v) == [
        "비교 완료: 수정된 셀 1개 · 새 행 1개", "⚠ 키가 중복되거나 비어 있는 행 2개는 내용 기준으로 비교함(열 머리글 우클릭 → 키 열에 추가)", NOTE,
        "머리글: 3행(자동)", "비교 제외 열: C", "10행 × 3열", USAGE]


def test_two_files_differing_only_in_formulas(win, tmp_path):  # noqa: F811
    v = _open(win, tmp_path, HOTELS, HOTELS)
    _late(v, "값 외 차이: 수식 4개")
    assert _parts(v) == ["비교 완료: 변경된 셀 없음", "값 외 차이: 수식 4개", "6행 × 3열"]


CAFES = "Nº;Café;Preço\r\n1;São;1,5\r\n2;Açaí;2\r\n3;Pão;3\r\n"
COMMAS = 'Nº,Café,Preço\r\n1,São,"1,5"\r\n2,Açaí,2\r\n3,Pão,3\r\n'


def test_two_csv_files(win, tmp_path):  # noqa: F811
    a = _write(tmp_path / "x.csv", CAFES, "cp1252")
    v = win.open_file_compare(a, _write(tmp_path / "y.csv", CAFES.replace("São", "Fado")))
    assert _wait(_done(v))
    assert _parts(v) == ["비교 완료: 수정된 셀 1개", "구분자: 세미콜론(추정)", "x.csv 인코딩: CP1252(추정)",
                         "4행 × 3열", USAGE]
    v = win.open_file_compare(a, _write(tmp_path / "z.csv", COMMAS))
    assert _wait(_done(v))
    assert _parts(v) == ["비교 완료: 변경된 셀 없음", "구분자가 다름: A 세미콜론(추정), B 쉼표",
                         "x.csv 인코딩: CP1252(추정)", "4행 × 3열"]


def test_two_files_after_a_key_change(win, tmp_path):  # noqa: F811
    v = _open(win, tmp_path, HOTELS, [*HOTELS, ["Z9", "Chur", 70]])
    v._on_key_col_changed(2)
    assert _wait(lambda: _parts(v)[0].startswith("키: "))
    assert _parts(v) == ["키: 1행 C열", "새 행 1개", "7행 × 3열", USAGE]


def test_three_files_with_every_note(win, tmp_path):  # noqa: F811
    v = win.open_merge3(_write(tmp_path / "l.csv", CAFES.replace("São", "Fado") + "4;Bolo;4\r\n"),
                        _write(tmp_path / "m.csv", CAFES),
                        _write(tmp_path / "r.csv", COMMAS.replace("São", "Chá"), "cp1252"))
    assert _wait(_done(v))
    late = "값 외 차이: 수식 4개 · 행 순서(왼쪽 3개, 오른쪽 1개) · 매크로(왼쪽)"
    _late(v, late)
    assert _parts(v) == [
        "비교 완료: 수정된 셀 1개 · 새 행 1개", "충돌 1(미해결 1) · 병합 준비 0 · 병합됨 0", late,
        "구분자가 다름: 왼쪽 세미콜론(추정), 가운데 세미콜론(추정), 오른쪽 쉼표", "오른쪽 파일 인코딩: CP1252(추정)", "5행 × 3열"]


def test_three_files_say_which_columns_are_left_out_on_return(win, tmp_path):  # noqa: F811
    """제외한 열이 있는 시트로 돌아오면 변경이 줄어 보이는 까닭을 2파일처럼 적는다."""
    left, right = [r[:] for r in HOTELS], [r[:] for r in HOTELS]
    left[1][1], right[1][1], right[2][2] = "Basel", "Genf", 5
    v = _open3(win, tmp_path, *({"Mai": rows, "Juni": HOTELS} for rows in (left, HOTELS, right)))
    v._on_columns_exclude_set([2], True)
    assert _parts(v) == ["비교 제외 열: C", "수정된 셀 1개", "충돌 1(미해결 1) · 병합 준비 0 · 병합됨 0"]
    v.panel_l.table._move_current_cell(*v._open_conflicts()[0])
    v._stage_selected("l>b")
    v.sheet_tabs.setCurrentIndex(1)
    assert _wait(_done(v)) and _parts(v)[0] == "비교 완료: 변경된 셀 없음"
    v.sheet_tabs.setCurrentIndex(0)
    assert _parts(v) == ["비교 완료: 수정된 셀 1개", "충돌 1(미해결 0) · 병합 준비 1 · 병합됨 0", "비교 제외 열: C",
                         "6행 × 3열"]


# ── 읽기 실패와 탭 ───────────────────────────────────────────────────────────

def test_a_failure_behind_another_tab_waits_there(win, tmp_path):  # noqa: F811
    good = _write(tmp_path / "x.csv", CAFES)
    front = win.open_file_compare(good, _write(tmp_path / "y.csv", CAFES))
    assert _wait(_done(front))
    shown = win.status.currentMessage()
    empty = _write(tmp_path / "empty.xlsx", "")
    back = win.open_file_compare(good, empty)
    win.tabs.setCurrentWidget(front)
    assert _wait(lambda: "불러오지 못했습니다" in back.status.currentMessage())
    assert win.status.currentMessage() == shown
    win.tabs.setCurrentWidget(back)
    assert win.status.currentMessage() == "B 파일을 불러오지 못했습니다: empty.xlsx  | 빈 파일(0바이트)입니다."
    assert win.tabs.tabToolTip(win.tabs.indexOf(back)) == f"A: {good}\nB: {empty}"


def test_a_folder_that_cannot_be_read_still_names_its_tab(win, tmp_path):  # noqa: F811
    old, other, gone = (tmp_path / n for n in ("2024", "2025", "2026"))
    old.mkdir(), other.mkdir()
    v = win.open_folder_compare(str(old), str(other))
    assert _wait(lambda: v.status.currentMessage().startswith("폴더 비교 완료: "))
    v._set_side("a", str(gone))
    v._rescan()
    assert _wait(lambda: _parts(v) == ["폴더를 불러오지 못했습니다: 2026", "폴더를 찾을 수 없습니다."])
    at = win.tabs.indexOf(v)
    assert "2026" in win.tabs.tabText(at) and win.tabs.tabToolTip(at) == f"A: {gone}\nB: {other}"
