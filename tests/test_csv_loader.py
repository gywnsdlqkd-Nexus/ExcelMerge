# -*- coding: utf-8 -*-
"""CSV/TSV 네이티브 비교(A안: 로딩·비교 전용) — 로더 동작 검증."""
from excelmerge.loaders import (
    load_csv_as_matrix, load_values_any, list_sheet_names,
    load_formula_flags_any, clear_values_cache, SUPPORTED_EXTS,
)
from excelmerge.diff_engine import compute_diff


def test_supported_exts_include_csv_tsv():
    assert ".csv" in SUPPORTED_EXTS and ".tsv" in SUPPORTED_EXTS


def test_csv_comma(tmp_path):
    p = tmp_path / "a.csv"
    p.write_text("ID,Name\n1,alpha\n2,beta\n", encoding="utf-8")
    m = load_csv_as_matrix(str(p))
    assert m == [["ID", "Name"], ["1", "alpha"], ["2", "beta"]]


def test_tsv_tab(tmp_path):
    p = tmp_path / "a.tsv"
    p.write_text("ID\tName\n1\talpha\n", encoding="utf-8")
    assert load_csv_as_matrix(str(p)) == [["ID", "Name"], ["1", "alpha"]]


def test_cp949_encoding(tmp_path):
    p = tmp_path / "kr.csv"
    p.write_bytes("ID,이름\n1,가나다\n".encode("cp949"))   # 한국어 cp949
    m = load_csv_as_matrix(str(p))
    assert m == [["ID", "이름"], ["1", "가나다"]]


# ── UTF-16 · BOM 판별(검수 formats-03: 실제 StringUsages.csv 가 UTF-16 LE) ──

import json

import pytest

from excelmerge.loaders import load_json_as_matrix, _decode_text_bytes

_KR_ROWS = [["Name", "Usage", "이름"], ["STR_A", "UI, 버튼", "가나다"], ["STR_B", "줄1\r\n줄2", "라마바"]]


def _csv_text(rows, delim=","):
    import csv as _csv
    import io as _io
    buf = _io.StringIO(newline="")
    _csv.writer(buf, delimiter=delim, lineterminator="\r\n").writerows(rows)
    return buf.getvalue()


@pytest.mark.parametrize("enc,bom", [
    ("utf-16-le", b"\xff\xfe"),          # Windows 「유니코드」 저장 · StringUsages.csv
    ("utf-16-be", b"\xfe\xff"),
    ("utf-16-le", b""),                  # BOM 없는 UTF-16 — NUL 바이트 패턴으로 판별
    ("utf-16-be", b""),
    ("utf-8", b"\xef\xbb\xbf"),
    ("utf-8", b""),
    ("cp949", b""),
])
@pytest.mark.parametrize("ext,delim", [(".csv", ","), (".tsv", "\t")])
def test_csv_tsv_encodings(tmp_path, enc, bom, ext, delim):
    p = tmp_path / f"t{ext}"
    p.write_bytes(bom + _csv_text(_KR_ROWS, delim).encode(enc))
    m = load_csv_as_matrix(str(p))
    assert m == _KR_ROWS
    assert not any("\x00" in c or "\ufffd" in c or "\ufeff" in c for r in m for c in r)


def test_utf16_csv_compares_like_utf8(tmp_path):
    """UTF-16 CSV 와 UTF-8 CSV 를 비교하면 머리글이 같고 바꾼 칸 하나만 다르다."""
    rows_b = [r[:] for r in _KR_ROWS]
    rows_b[1][2] = "바뀜"
    a = tmp_path / "a.csv"; a.write_bytes(b"\xff\xfe" + _csv_text(_KR_ROWS).encode("utf-16-le"))
    b = tmp_path / "b.csv"; b.write_bytes(_csv_text(rows_b).encode("utf-8"))
    clear_values_cache()
    ma, mb = load_values_any(str(a)), load_values_any(str(b))
    assert ma[0] == mb[0] == ["Name", "Usage", "이름"]
    m, _ = compute_diff(ma, mb, key_col=0, key_row=0)
    changed = [(r, c) for r, row in enumerate(m) for c, cell in enumerate(row)
               if cell[0] == "modified"]
    assert changed == [(1, 2)]


@pytest.mark.parametrize("enc,bom", [
    ("utf-16-le", b"\xff\xfe"), ("utf-16-be", b"\xfe\xff"),
    ("utf-16-le", b""), ("utf-16-be", b""),
    ("utf-8", b"\xef\xbb\xbf"), ("utf-8", b""),
])
def test_json_encodings(tmp_path, enc, bom):
    recs = [{"ID": 1, "Text": "가나다"}, {"ID": 2, "Text": "line"}]
    p = tmp_path / "t.json"
    p.write_bytes(bom + json.dumps(recs, ensure_ascii=False).encode(enc))
    assert load_json_as_matrix(str(p)) == [["ID", "Text"], ["1", "가나다"], ["2", "line"]]


def test_json_utf16_without_orjson(tmp_path, monkeypatch):
    """orjson 이 없는 환경(표준 json 경로)에서도 UTF-16 JSON 을 읽는다."""
    import excelmerge.loaders as L
    monkeypatch.setattr(L, "_get_orjson", lambda: None)
    p = tmp_path / "t.json"
    p.write_bytes(b"\xff\xfe" + json.dumps({"a": {"b": "값"}}, ensure_ascii=False).encode("utf-16-le"))
    assert load_json_as_matrix(str(p)) == [["path", "value"], ["a.b", "값"]]


def test_decode_text_does_not_mistake_plain_text_for_utf16():
    """NUL 이 없는 보통 파일 · 한쪽 자리에만 몰리지 않은 NUL 은 UTF-16 으로 보지 않는다."""
    assert _decode_text_bytes("ID,이름\n".encode("utf-8")) == "ID,이름\n"
    assert _decode_text_bytes("ID,이름\n".encode("cp949")) == "ID,이름\n"
    mixed = bytes([0, 0, 65, 66, 0, 0, 67, 68] * 8)      # 짝·홀 자리 모두 NUL
    assert _decode_text_bytes(mixed) == mixed.decode("utf-8")


def test_quoted_and_ragged(tmp_path):
    p = tmp_path / "q.csv"
    # 따옴표 안의 쉼표/개행 + 열 수 불균일 (개행 변환 없이 정확히 쓰려고 bytes 사용)
    p.write_bytes(b'a,b,c\n"x,y","line1\nline2"\nsolo\n')
    m = load_csv_as_matrix(str(p))
    assert m[0] == ["a", "b", "c"]
    assert m[1] == ["x,y", "line1\nline2", ""]      # 3열로 패딩
    assert m[2] == ["solo", "", ""]


def test_load_values_any_dispatches_csv(tmp_path):
    p = tmp_path / "v.csv"
    p.write_text("K,V\n1,a\n", encoding="utf-8")
    clear_values_cache()
    assert load_values_any(str(p)) == [["K", "V"], ["1", "a"]]
    assert list_sheet_names(str(p)) == []          # 단일 시트 → 탭 숨김
    assert load_formula_flags_any(str(p)) == set()  # 수식 개념 없음


def test_compare_two_csv(tmp_path):
    a = tmp_path / "a.csv"; a.write_text("ID,V\n1,x\n2,y\n", encoding="utf-8")
    b = tmp_path / "b.csv"; b.write_text("ID,V\n1,x\n2,Z\n", encoding="utf-8")
    ma = load_values_any(str(a)); mb = load_values_any(str(b))
    m, meta = compute_diff(ma, mb, key_col=0, key_row=0)
    # 2행(ID=2)의 V열이 modified
    assert m[2][1][0] == "modified"


def test_a_broken_utf16_csv_says_why_in_korean(tmp_path):
    """BOM 은 UTF-16 인데 중간에 바이트 하나가 끼어 정렬이 깨진 파일 — 나머지가 한 칸이 돼 csv 가 거절한다.
    예전엔 영어 내부 메시지('field larger than field limit')만 떴다(검수 보완 F8)."""
    import pytest as _pytest
    from excelmerge.loaders import load_csv_as_matrix
    rows = "\r\n".join(f"K{i},{'가' * 40},{i}" for i in range(4000))
    data = ("ID,Text,N\r\n" + rows).encode("utf-16")
    half = len(data) // 3
    p = tmp_path / "broken.csv"
    p.write_bytes(data[:half] + b"_QA" + data[half:])
    with _pytest.raises(ValueError) as ei:
        load_csv_as_matrix(str(p))
    assert "CSV 파일을 불러오지 못했습니다" in str(ei.value) and "인코딩" in str(ei.value)


# ── 검수 보완 2회차 F8 ────────────────────────────────────────────────────────

def _u16_rows(n=40):
    return "".join(f"{i},name{i},val{i}\r\n" for i in range(1, n + 1))


def test_a_small_utf16_file_with_an_inserted_byte_is_reported(tmp_path):
    """BOM 이 있는 UTF-16 파일 중간에 바이트가 끼면 예전엔 대체 문자로 풀려 행이 빠진 채 경고 없이 비교됐다.
    이제 깨졌다고 알린다(파일 경로 포함)."""
    from excelmerge.loaders import BrokenUtf16Error, load_csv_as_matrix
    raw = b"\xff\xfe" + ("ID,Name,V\r\n" + _u16_rows()).encode("utf-16-le")
    ok = tmp_path / "ok.csv"
    ok.write_bytes(raw)
    assert len(load_csv_as_matrix(str(ok))) == 41
    bad = tmp_path / "bad.csv"
    bad.write_bytes(raw[:101] + b"X" + raw[101:])
    with pytest.raises(BrokenUtf16Error) as ei:
        load_csv_as_matrix(str(bad))
    assert "CSV 파일을 불러오지 못했습니다" in str(ei.value) and "UTF-16 인코딩이 손상" in str(ei.value)
    assert str(bad) in str(ei.value)
    # BOM 없는 UTF-16 이 홀수 길이로 잘린 것도
    nobom = tmp_path / "nobom.csv"
    nobom.write_bytes(("ID,Name,V\r\n" + _u16_rows()).encode("utf-16-le")[:-1])
    with pytest.raises(BrokenUtf16Error):
        load_csv_as_matrix(str(nobom))


def test_utf32_bom_is_not_read_as_utf16(tmp_path):
    from excelmerge.loaders import load_csv_as_matrix
    for enc, bom in (("utf-32-le", b"\xff\xfe\x00\x00"), ("utf-32-be", b"\x00\x00\xfe\xff")):
        p = tmp_path / f"{enc}.csv"
        p.write_bytes(bom + "ID,이름\r\n1,가\r\n".encode(enc))
        assert load_csv_as_matrix(str(p)) == [["ID", "이름"], ["1", "가"]]


# ── 검수 보완 3회차 F8 ────────────────────────────────────────────────────────

def _lone_rows():
    rows = [["ID", "Name", "V"]] + [[str(i), f"name{i}", f"val{i}"] for i in range(1, 41)]
    rows[6][2] = "잘린 이모지 \ud83d 끝"
    return rows, "".join(",".join(r) + "\r\n" for r in rows)


@pytest.mark.parametrize("enc,bom", [("utf-16-le", b"\xff\xfe"), ("utf-16-be", b"\xfe\xff")])
def test_a_lone_surrogate_in_a_bom_utf16_csv_is_replaced_with_a_note(tmp_path, enc, bom):
    """BOM 이 있는 정상 UTF-16(바이트 수 짝수)에 짝 없는 서로게이트 한 글자만 있으면 그 글자만 \\uNNNN 꼴로
    보이고 안내를 남긴다 — 예전엔 파일 전체를 '깨져 있음' 으로 거절했다(검수 보완 3회차 F8)."""
    from excelmerge.loaders import load_csv_as_matrix, text_decode_note
    rows, text = _lone_rows()
    p = tmp_path / "lone.csv"
    p.write_bytes(bom + text.encode(enc, "surrogatepass"))
    m = load_csv_as_matrix(str(p))
    assert len(m) == 41
    assert m[6][2] == "잘린 이모지 \\ud83d 끝"
    assert [r for i, r in enumerate(m) if i != 6] == [r for i, r in enumerate(rows) if i != 6]
    note = text_decode_note(str(p))
    assert "손상된 문자 1개" in note and "lone.csv" in note
    # 정상 파일로 바뀌면 안내도 사라진다
    p.write_bytes(bom + "ID,V\r\n1,a\r\n".encode(enc))
    assert load_csv_as_matrix(str(p)) == [["ID", "V"], ["1", "a"]]
    assert text_decode_note(str(p)) == ""


def test_a_lone_surrogate_in_a_bom_utf16_json_is_replaced(tmp_path):
    from excelmerge.loaders import load_json_as_matrix, text_decode_note
    p = tmp_path / "lone.json"
    body = '[{"ID": "1", "T": "a\ud83d"}, {"ID": "2", "T": "b"}]'
    p.write_bytes(b"\xff\xfe" + body.encode("utf-16-le", "surrogatepass"))
    m = load_json_as_matrix(str(p))
    assert m[1][1] == "a\\ud83d" and m[2][1] == "b"
    assert "손상된 문자 1개" in text_decode_note(str(p))


def test_odd_length_bom_utf16_is_still_refused(tmp_path):
    """바이트 수가 홀수면(중간에 바이트가 낌 · 끝이 잘림) 짝 없는 서로게이트가 섞여도 그대로 거절한다."""
    from excelmerge.loaders import BrokenUtf16Error, load_csv_as_matrix
    _rows, text = _lone_rows()
    raw = b"\xff\xfe" + text.encode("utf-16-le", "surrogatepass")
    p = tmp_path / "odd.csv"
    p.write_bytes(raw[:101] + b"X" + raw[101:])
    with pytest.raises(BrokenUtf16Error):
        load_csv_as_matrix(str(p))


def test_utf16_le_whose_first_char_is_nul_is_not_refused_as_utf32(tmp_path):
    """UTF-16 LE 의 첫 글자가 U+0000 이면 앞 4바이트가 UTF-32 LE BOM 과 같다 — UTF-32 로 풀리지 않으면 UTF-16 LE
    로 읽는다(예전엔 'UTF-16 파일이 깨져 있습니다' 로 거절했다, 검수 보완 3회차 F8)."""
    from excelmerge.loaders import load_csv_as_matrix
    p = tmp_path / "nul.csv"
    p.write_bytes(b"\xff\xfe" + "\x00ID,V\r\n1,a\r\n".encode("utf-16-le"))
    assert load_csv_as_matrix(str(p)) == [["\x00ID", "V"], ["1", "a"]]


@pytest.mark.parametrize("damage", ["trunc2", "insert2", "badcp"])
def test_a_broken_utf32_le_file_is_refused_not_read_as_utf16(tmp_path, damage):
    """깨진 UTF-32 LE(바이트 수는 짝수 — 끝 2바이트 잘림 · 2바이트 삽입 · 범위 밖 코드포인트)는 UTF-16 LE 로 다시
    읽지 않고 거절한다. 다시 읽으면 'I\\x00D\\x00' 처럼 모든 칸에 NUL 이 낀 표가 경고 없이 열렸다(검수 보완 4회차,
    0752811 회귀). 첫 글자가 U+0000 인 진짜 UTF-16 LE 는 위 시험처럼 계속 열린다."""
    from excelmerge.loaders import BrokenUtf16Error, load_csv_as_matrix
    raw = b"\xff\xfe\x00\x00" + ("ID,Name,V\r\n" + _u16_rows()).encode("utf-32-le")
    ok = tmp_path / "ok.csv"
    ok.write_bytes(raw)
    assert len(load_csv_as_matrix(str(ok))) == 41
    if damage == "trunc2":
        bad = raw[:-2]
    elif damage == "insert2":
        bad = raw[:400] + b"XY" + raw[400:]
    else:
        bad = raw[:400] + (0x110000).to_bytes(4, "little") + raw[404:]
    assert len(bad) % 2 == 0
    p = tmp_path / f"{damage}.csv"
    p.write_bytes(bad)
    with pytest.raises(BrokenUtf16Error):
        load_csv_as_matrix(str(p))


def test_compare_status_shows_the_lone_surrogate_note(qapp, tmp_path, monkeypatch):
    """화면은 '비교 완료' 상태바에 바꾼 글자 안내를 덧붙인다 — 조용히 바꾸지 않는다."""
    import time
    from PyQt5.QtWidgets import QApplication
    from excelmerge import diff_view as dv
    from excelmerge.main_window import MainWindow
    for name in ("information", "warning", "critical"):
        monkeypatch.setattr(dv.QMessageBox, name, staticmethod(lambda *a, **k: None))
    rows, text = _lone_rows()
    a = tmp_path / "a.csv"
    a.write_bytes(b"\xff\xfe" + "".join(",".join(r) + "\r\n" for r in
                                        [r if i != 6 else [r[0], r[1], "ok"]
                                         for i, r in enumerate(rows)]).encode("utf-16-le"))
    b = tmp_path / "b.csv"
    b.write_bytes(b"\xff\xfe" + text.encode("utf-16-le", "surrogatepass"))
    w = MainWindow()
    w.show()
    try:
        v = w.open_file_compare(str(a), str(b))
        end = time.time() + 20
        while time.time() < end and not v.status.currentMessage().startswith("비교 완료"):
            QApplication.instance().processEvents()
            time.sleep(0.01)
        msg = v.status.currentMessage()
        assert msg.startswith("비교 완료") and "b.csv: 손상된 문자 1개" in msg, msg
        assert "a.csv:" not in msg
    finally:
        w.close()
        w.deleteLater()
        qapp.processEvents()
