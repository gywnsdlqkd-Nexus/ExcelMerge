"""키 열 대소문자 무시 — 대소문자만 다른 키는 같은 행으로 맞춘다.

심즈 MTF 와 빌드 추출본을 비교하면 TextID 대소문자만 다른 26건이 '삭제 + 신규'로 갈라졌다.
"""
from excelmerge.constants import STATUS_SAME, STATUS_MODIFIED
from excelmerge.diff_engine import compute_diff, count_dropped_key_rows, match_key
from excelmerge.diff3_engine import compute_diff3, count_dropped3

HEAD = ["TextID", "ko"]


def test_match_key_casefold_and_passthrough():
    assert match_key("UITable.Foo_BAR") == match_key("uitable.foo_bar")
    assert match_key("") == ""
    assert match_key(None) is None


def test_two_way_case_only_key_is_same_row():
    a = [HEAD, ["Item.ItemName_A", "검"], ["PCTable.PcName_Leah", "레아"]]
    b = [HEAD, ["item.itemname_a", "검"], ["PCTable.PcName_Leah", "레아!"]]
    dm, meta = compute_diff(a, b, key_col=0, key_row=0)
    body = list(zip(dm[1:], meta[1:]))
    assert len(body) == 2                      # 삭제 + 신규로 갈라지지 않는다
    assert all(ai is not None and bi is not None for _, (ai, bi) in body)
    row, _ = body[0]
    assert row[0] == (STATUS_MODIFIED, "Item.ItemName_A", "item.itemname_a")  # 키 칸 차이는 보인다
    assert row[1][0] == STATUS_SAME
    assert body[1][0][1][0] == STATUS_MODIFIED


def test_two_way_new_row_still_new():
    a = [HEAD, ["A.Key1", "가"]]
    b = [HEAD, ["a.key1", "가"], ["A.Key2", "나"]]
    dm, meta = compute_diff(a, b, key_col=0, key_row=0)
    assert [m for m in meta[1:]] == [(1, 1), (None, 2)]


def test_case_variant_keys_in_one_file_are_different_rows():
    # 한 파일 안에 대소문자만 다른 키 둘 → 다른 키다. 정확히 같은 키끼리만 맞추고 중복으로 세지 않는다
    a = [HEAD, ["K.Abc", "1"], ["K.ABC", "2"]]
    b = [HEAD, ["K.Abc", "1"]]
    assert count_dropped_key_rows(a, b, key_col=0, key_row=0) == 0
    dm, meta = compute_diff(a, b, key_col=0, key_row=0)
    assert meta[1:] == [(1, 1), (2, None)]


def test_three_way_case_only_key_is_same_row():
    base = [HEAD, ["T.Key_A", "가"], ["T.Key_B", "나"]]
    left = [HEAD, ["t.key_a", "가"], ["T.Key_B", "나"]]
    right = [HEAD, ["T.Key_A", "가"], ["T.KEY_B", "나!"]]
    matrix, meta = compute_diff3(left, base, right, key_col=0, key_row=0)
    body = meta[1:]
    assert len(body) == 2
    assert all(None not in m for m in body)
    assert count_dropped3(left, base, right, None, 0, 0) == 0
