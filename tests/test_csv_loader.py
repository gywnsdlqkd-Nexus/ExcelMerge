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
    assert "CSV 를 읽지 못했습니다" in str(ei.value) and "인코딩" in str(ei.value)
