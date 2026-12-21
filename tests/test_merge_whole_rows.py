# -*- coding: utf-8 -*-
"""2파일 병합 — 한쪽에만 있는 행은 **행째로** 준비·저장한다(반쪽 행 · 빈 행 방지).

검수(2026-12-21)에서 나온 것:
  · 대상에 없는 행의 칸 하나만(또는 열 머리글로 열 전체를) 병합하면 키 없는 반쪽 행이 붙었다.
  · 대상에만 있는 행을 지우는데, 빈 글자('')를 가리키는 공유 문자열 칸 하나가 '값' 으로 읽혀
    행 삭제 승격이 막히고 빈 행이 남았다(44차 Data_EventMain_CS ID 201003 — Q40 = 1176번 '').
모두 합성 데이터다(공개 저장소 — 실데이터 금지).
"""
import zipfile

import openpyxl
import pytest

from excelmerge.constants import DIR_A2B, DIR_B2A
from excelmerge.diff_engine import compute_diff, match_columns
from excelmerge.loaders import clear_values_cache, load_values_any
from excelmerge.merge_build import build_side_patches, expand_whole_rows, whole_row_unstage
from excelmerge.staging import stageable_cells
from excelmerge.workers import StagedMergeWorker
from excelmerge import xlsx_writer as xw

M = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


# ── 순수 규칙 ─────────────────────────────────────────────────────────────────

def _matrix():
    # r0 머리글, r1 양쪽, r2 A 에만(새 행), r3 B 에만(지울 행)
    m = [
        [("same", "ID", "ID"), ("same", "V", "V"), ("same", "W", "W")],
        [("same", "k1", "k1"), ("modified", "a", "b"), ("modified", "x", "y")],
        [("added", "k2", ""), ("added", "v2", ""), ("same", "", "")],
        [("deleted", "", "k3"), ("deleted", "", "v3"), ("deleted", "", "w3")],
    ]
    meta = [(0, 0), (1, 1), (2, None), (None, 2)]
    return m, meta


def test_one_cell_of_a_new_row_takes_the_whole_row():
    m, meta = _matrix()
    got = expand_whole_rows(DIR_A2B, m, meta, {(2, 1)})
    assert got == {(2, 0), (2, 1)}          # 빈 칸(same)은 쓸 것이 없다
    p, ins, _s = build_side_patches(DIR_A2B, m, meta, {k: DIR_A2B for k in got})
    assert p == {} and [c for c, _v, _r in ins[2]] == [0, 1], ins


def test_one_cell_of_a_target_only_row_deletes_the_row():
    m, meta = _matrix()
    got = expand_whole_rows(DIR_A2B, m, meta, {(3, 2)})
    assert got == {(3, 0), (3, 1), (3, 2)}
    p, ins, _s = build_side_patches(DIR_A2B, m, meta, {k: DIR_A2B for k in got})
    assert p == {"A3": "", "B3": "", "C3": ""} and ins == {}


def test_rows_on_both_sides_stay_cell_by_cell():
    m, meta = _matrix()
    assert expand_whole_rows(DIR_A2B, m, meta, {(1, 1)}) == {(1, 1)}


def test_a_column_header_selection_takes_whole_one_side_rows():
    """열 머리글로 V 열 전체를 준비 → 한쪽에만 있는 행은 행째, 양쪽 행은 그 칸만."""
    m, meta = _matrix()
    col = stageable_cells(m, {(r, 1) for r in range(len(m))})
    got = expand_whole_rows(DIR_A2B, m, meta, col)
    assert got == {(1, 1), (2, 0), (2, 1), (3, 0), (3, 1), (3, 2)}


def test_direction_decides_which_side_is_missing():
    """B→A 에서는 r2(A 에만)가 '지울 행', r3(B 에만)이 '새 행' 이다."""
    m, meta = _matrix()
    assert expand_whole_rows(DIR_B2A, m, meta, {(2, 0)}) == {(2, 0), (2, 1)}
    assert expand_whole_rows(DIR_B2A, m, meta, {(3, 1)}) == {(3, 0), (3, 1), (3, 2)}


def test_target_missing_columns_are_left_out():
    """열 매칭: 대상(B)에 없는 열은 새 행에 쓸 자리가 없다 — 끼워 넣지 않는다."""
    m = [[("same", "ID", "ID"), ("added", "X", "")],
         [("added", "k2", ""), ("added", "x2", "")]]
    meta = [(0, 0), (1, None)]
    cm = [(0, 0), (1, None)]                 # 화면 1열은 A 에만 있다
    assert expand_whole_rows(DIR_A2B, m, meta, {(1, 0)}, cm) == {(1, 0)}


def test_unstaging_one_cell_releases_the_whole_one_side_row():
    m, meta = _matrix()
    staged = {(2, 0): DIR_A2B, (2, 1): DIR_A2B, (1, 1): DIR_A2B, (1, 2): DIR_A2B}
    assert whole_row_unstage(meta, {(2, 1)}, staged) == {(2, 0), (2, 1)}
    assert whole_row_unstage(meta, {(1, 1)}, staged) == {(1, 1)}


# ── 빈 행 승격: 공유 문자열은 번호가 아니라 글자로 ──────────────────────────────

def _sst_book(path, rows, sst):
    """rows = [[('s', idx) | ('n', '1') | None, ...]] — 공유 문자열이 든 최소 통합문서."""
    def cell(r, c, v):
        ref = xw._cell_ref(r, c)
        if v is None:
            return ""
        kind, raw = v
        t = ' t="s"' if kind == "s" else ""
        return f'<c r="{ref}"{t}><v>{raw}</v></c>'
    body = "".join(f'<row r="{r + 1}">' + "".join(cell(r, c, v) for c, v in enumerate(row))
                   + "</row>" for r, row in enumerate(rows))
    sheet = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="{M}"><sheetData>{body}</sheetData></worksheet>'
    sis = "".join(f"<si><t>{t}</t></si>" if t else "<si><t/></si>" for t in sst)
    members = {
        "[Content_Types].xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
            '</Types>'),
        "_rels/.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            '</Relationships>'),
        "xl/workbook.xml": (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="{M}" xmlns:r="{R}">'
            '<sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>'),
        "xl/_rels/workbook.xml.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>'
            '</Relationships>'),
        "xl/worksheets/sheet1.xml": sheet,
        "xl/sharedStrings.xml": (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="{M}" '
            f'count="{len(sst)}" uniqueCount="{len(sst)}">{sis}</sst>'),
    }
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in members.items():
            z.writestr(n, d)
    return str(path)


SST = ["ID", "V", "Q", "", "keep", "gone"]   # 3번이 빈 글자


@pytest.fixture
def target(tmp_path):
    # 3행(k3)을 지운다: A3·B3 은 패치, C3 은 빈 글자(sst 3) — 같음이라 패치가 안 붙는다
    return _sst_book(tmp_path / "b.xlsx", [
        [("s", 0), ("s", 1), ("s", 2)],
        [("n", "1"), ("s", 4), ("s", 4)],
        [("n", "3"), ("s", 5), ("s", 3)],
    ], SST)


@pytest.mark.parametrize("mode", ["0", ""])
def test_an_empty_shared_string_does_not_block_row_deletion(target, monkeypatch, mode):
    monkeypatch.setenv("EXCELMERGE_NATIVE", mode)
    got = xw._promote_empty_cols_to_delete({"A3": "", "B3": ""}, set(), target, "Data")
    assert got[1] == {3} and got[0] == {}, got


@pytest.mark.parametrize("mode", ["0", ""])
def test_a_shared_string_with_text_still_blocks(target, monkeypatch, mode):
    """B3 만 비우면 C3('' 아님 — 'keep' 으로 바꾼 파일)이 남아 행을 지우지 않는다."""
    monkeypatch.setenv("EXCELMERGE_NATIVE", mode)
    p = _sst_book(target.replace("b.xlsx", "c.xlsx"), [
        [("s", 0), ("s", 1), ("s", 2)],
        [("n", "3"), ("s", 5), ("s", 4)],
    ], SST)
    got = xw._promote_empty_cols_to_delete({"A2": "", "B2": ""}, set(), p, "Data")
    assert got[1] == set(), got


def test_native_and_oracle_agree_on_shared_strings(target, monkeypatch):
    """Rust(N1)는 공유 문자열 글자를 못 보므로 그것으로 갈리는 행은 NOT_SURE(N1.sst) →
    파이썬이 판단한다. 어느 쪽이든 결과는 같아야 하고, 갈리지 않는 경우는 Rust 가 끝낸다."""
    import native_s1_support as S
    S.need_native()
    cases = [({"A3": "", "B3": ""}, "refused"), ({"A3": ""}, "refused"),
             ({"B2": ""}, "completions"), ({"A2": "", "B2": "", "C2": ""}, "completions")]
    for patches, how in cases:
        scope = S.scope_in(monkeypatch, "")
        a = xw._promote_empty_cols_to_delete(dict(patches), set(), target, "Data",
                                             native_scope=scope)
        b = xw._promote_empty_cols_to_delete_py(dict(patches), set(), target, "Data")
        assert a == b, patches
        c = S.counts(scope, "promote")
        if how == "refused":
            assert c["refused"] == {"N1.sst": 1}, c
        else:
            assert c["completions"] == 1, (patches, c)


def test_rich_inline_text_counts_as_a_value(tmp_path):
    """서식 조각(<r><t>)만 있는 인라인 문자열도 보이는 값이다 — 승격하면 데이터가 사라진다."""
    sheet = (f'<worksheet xmlns="{M}"><sheetData><row r="1"><c r="A1"><v>1</v></c>'
             '<c r="B1" t="inlineStr"><is><r><t>보임</t></r></is></c></row></sheetData></worksheet>')
    p = tmp_path / "r.xlsx"
    with zipfile.ZipFile(p, "w") as z:
        z.writestr("xl/worksheets/sheet1.xml", sheet)
    got = xw._promote_empty_cols_to_delete_py({"A1": ""}, set(), str(p), None)
    assert got[1] == set(), got


# ── 끝까지: 화면 준비 → 저장 ─────────────────────────────────────────────────

def _save(pa, pb, staged_cells, direction=DIR_A2B):
    clear_values_cache()
    a, b = load_values_any(pa, None, "Data"), load_values_any(pb, None, "Data")
    cm = match_columns(a, b)
    m, meta = compute_diff(a, b, key_col=0, key_row=0, col_meta=cm)
    cells = staged_cells(m, meta)
    w = StagedMergeWorker("", pb, m, meta, {c: direction for c in cells}, "Data", pa, "Data", cm)
    out = {}
    w.done.connect(lambda n: out.setdefault("done", n))
    w.error.connect(lambda e: out.setdefault("error", e))
    w.run()
    assert "error" not in out, out["error"]
    clear_values_cache()
    return out["done"], load_values_any(pb, None, "Data")


def test_saving_one_cell_of_a_new_row_writes_the_whole_row(tmp_path):
    wa = openpyxl.Workbook(); ws = wa.active; ws.title = "Data"
    for r in (["ID", "Name", "Note"], ["k1", "a", "n1"], ["k2", "b", "n2"]):
        ws.append(r)
    wa.save(tmp_path / "a.xlsx")
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Data"
    for r in (["ID", "Name", "Note"], ["k1", "a", "n1"]):
        ws.append(r)
    wb.save(tmp_path / "b.xlsx")
    pa, pb = str(tmp_path / "a.xlsx"), str(tmp_path / "b.xlsx")

    def one_note_cell(m, meta):
        r = next(i for i, (x, y) in enumerate(meta) if y is None)
        return {(r, 2)}                      # Note 칸 하나만 — 저장은 행째로
    n, rows = _save(pa, pb, one_note_cell)
    assert rows == [["ID", "Name", "Note"], ["k1", "a", "n1"], ["k2", "b", "n2"]], rows
    assert n == 3, "저장 개수는 실제로 쓴 칸 수(행째 3칸)여야 한다"


def test_deleting_a_row_with_an_empty_shared_string_leaves_no_blank_row(tmp_path, target):
    """대상에만 있는 행 → 행 삭제. 빈 글자 칸이 있어도 빈 행이 남지 않는다."""
    pa = _sst_book(tmp_path / "a.xlsx", [
        [("s", 0), ("s", 1), ("s", 2)],
        [("n", "1"), ("s", 4), ("s", 4)],
    ], SST)

    def one_cell(m, meta):
        r = next(i for i, (x, y) in enumerate(meta) if x is None)
        return {(r, 1)}
    _n, rows = _save(pa, target, one_cell)
    assert rows == [["ID", "V", "Q"], ["1", "keep", "keep"]], rows


def test_unstaging_many_new_rows_is_linear():
    """새 행이 많을 때 준비 취소가 칸 수의 제곱으로 느려지지 않는다(검수 보완 F4: 600행 × 40열이 25초)."""
    import time as _t
    rows, cols = 600, 40
    meta = [(i, None) for i in range(rows)]
    staged = {(r, c): DIR_A2B for r in range(rows) for c in range(cols)}
    t0 = _t.perf_counter()
    got = whole_row_unstage(meta, set(staged), staged)
    took = _t.perf_counter() - t0
    assert got == set(staged)
    assert took < 1.0, f"{took:.2f}초"
    # 한 칸만 풀어도 그 행 전체, 다른 행은 그대로
    assert whole_row_unstage(meta, {(5, 3)}, staged) == {(5, c) for c in range(cols)}
