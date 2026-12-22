# -*- coding: utf-8 -*-
"""v238 — v237 에서 느려진 병합 저장 되돌리기. 빨라진 길의 결과가 파이썬과 같은지 본다.

  1. 앞뒤 공백 글자(xml:space="preserve")가 든 저장도 네이티브 검사로 끝난다.
  2. 공유 문자열 칸만 남은 행의 삭제 승격을 네이티브가 끝낸다.
  3. 소스 시트는 저장마다 한 번만 읽는다(서식 번호와 값 종류를 함께).
세 가지 모두 v237 고정 사본 또는 파이썬 경로와 대조한다. 합성 자료만 쓴다.
"""
import io
import itertools
import random
import types
import zipfile

import pytest

import native_s1_support as S
from excelmerge import xlsx_writer as xw

H = ["ID", "V", "W"]


def _row(body, r=1):
    return '<row r="%d">%s</row>' % (r, body)


# ── 1. xml:space="preserve" ──────────────────────────────────────────────────

def _spaced_pair(folder):
    a = S.xlsx(folder / "a.xlsx", {"Data": [H, [1, " 앞", "p"], [2, "뒤\n", "q"], [3, "new", " "]]})
    b = S.xlsx(folder / "b.xlsx", {"Data": [H, [1, "앞", "p"], [2, "뒤", "q"]]})
    return a, b


@pytest.mark.parametrize("mode", ["1", "strict"])
def test_save_with_edge_spaces_stays_native(mode, tmp_path, monkeypatch):
    """v237 은 앞뒤 공백 글자가 한 칸만 있어도 두 검사가 W6.xml_attr 로 거절했다."""
    S.need_native()
    monkeypatch.setenv("EXCELMERGE_NATIVE", mode)
    from excelmerge import native
    native.reset_stats()
    a, b = _spaced_pair(tmp_path)
    done, err = S.run_two_way(a, b, "Data")
    assert err == [] and done, err
    with zipfile.ZipFile(b) as z:
        assert b'<t xml:space="preserve">' in z.read("xl/worksheets/sheet1.xml")
    c = native.recent_scopes()[-1]["counters"]
    for op in ("order_scan", "formula_scan", "cell_styles", "promote"):
        assert c[op]["attempts"] == c[op]["completions"] == 1 and not c[op]["refused"], (op, c[op])
    from excelmerge.loaders import clear_values_cache, load_values_any
    clear_values_cache()
    assert load_values_any(b, None, "Data") == [H, ["1", " 앞", "p"], ["2", "뒤\n", "q"], ["3", "new", " "]]


_T = '<c r="A1" t="inlineStr"><is>%s</is></c>'
XML_SPACE = [
    # (셀, 네이티브가 받는가)
    (_T % '<t xml:space="preserve"> x </t>', True),
    (_T % "<t xml:space='preserve'> x </t>", True),
    (_T % '<t xml:space = "preserve"/>', True),
    (_T % '<r><rPr><b/></rPr><t xml:space="preserve"> x</t></r><r><t>y</t></r>', True),
    (_T % '<t>x</t><rPh sb="0" eb="1"><t xml:space="preserve"> x </t></rPh>', True),
    ('<c r="A1" t="str"><f xml:space="preserve"> B1 </f><v xml:space="preserve"> x </v></c>', True),
    ('<c r="A1"><f t="shared" ref="A1" si="0" xml:space="preserve"> B1 </f><v>1</v></c>', True),
    (_T % '<t xml:space="default"> x </t>', False),
    (_T % '<t xml:space="PRESERVE"> x </t>', False),
    (_T % '<t xml:space=" preserve"> x </t>', False),
    (_T % '<t xml:space="preserve "> x </t>', False),
    (_T % '<t xml:space=""> x </t>', False),
    (_T % '<t xml:space="&#112;reserve"> x </t>', False),
    (_T % '<t xml:space="preserve" xml:lang="ko"> x </t>', False),
    (_T % '<t xml:lang="preserve"> x </t>', False),
    (_T % '<t xml:Space="preserve"> x </t>', False),
    (_T % '<t xml:space="preserve" xml:space="preserve"> x </t>', False),
    (_T % '<t xml:space="preserve" xml:id="1"> x </t>', False),
    (_T % '<t xmlns:xml="http://www.w3.org/XML/1998/namespace" xml:space="preserve"> x </t>', False),
    (_T % '<t xmlns:q="http://www.w3.org/XML/1998/namespace" q:space="preserve"> x </t>', False),
    (_T % '<t XML:space="preserve"> x </t>', False),
    (_T % '<r xml:space="preserve"><t> x </t></r>', False),
    ('<c r="A1" t="inlineStr"><is xml:space="preserve"><t> x </t></is></c>', False),
    ('<c r="A1" xml:space="preserve"><v>1</v></c>', False),
    (_T % '<t xml:space="preserve"><![CDATA[ x ]]></t>', False),
]


@pytest.mark.parametrize("cell, native_ok", XML_SPACE, ids=range(len(XML_SPACE)))
def test_xml_space_boundary(cell, native_ok, tmp_path, monkeypatch):
    m = S.need_native()
    data = S.sheet(_row(cell))
    assert (m.g_classify(data) is None) == native_ok
    for name in ("_sheet_order_mismatches", "_formula_mismatches"):
        want = S.run_oracle(S.oracle(name), S.scan_zip([data]), 5)
        if native_ok:
            assert want == ("ok", []), name          # CLEAN 이라 답한 것은 파이썬도 이상이 없다
        got = S.run_oracle(getattr(xw, name), S.scan_zip([data]), 5,
                           native_scope=S.scope_in(monkeypatch, ""))
        assert got == want, name
    # 이 허용이 다른 판정(승격 · 소스 칸)에 새지 않는다
    p = S.write_workbook(tmp_path / "x.xlsx", [data.replace(b"</row>", b'<c r="B1"><v>1</v></c></row>')])
    for patches in ({"B1": ""}, {"A1": "", "B1": ""}):
        assert (xw._promote_empty_cols_to_delete(patches, set(), p, None, native_scope=S.scope_in(monkeypatch, ""))
                == xw._promote_empty_cols_to_delete_py(patches, set(), p, None))


def test_xml_space_does_not_hide_findings(tmp_path, monkeypatch):
    """공백 표시가 있어도 순서 · 수식 이상은 파이썬과 똑같이 보고한다."""
    S.need_native()
    sp = '<c r="%s" t="inlineStr"><is><t xml:space="preserve"> x </t></is></c>'
    bad = [_row(sp % "B1" + sp % "A1"),
           _row(sp % "A1", 2) + _row(sp % "A1", 1),
           _row(sp % "A2"),
           _row(sp % "A1" + '<c r="B1"><f t="shared" si="3" xml:space="preserve"> </f></c>'),
           _row(sp % "A1" + '<c r="B1"><f t="shared" ref="B1" si="3" xml:space="preserve"> </f></c>')]
    n = 0
    for body in bad:
        for name in ("_sheet_order_mismatches", "_formula_mismatches"):
            data = [S.sheet(body)]
            want = S.oracle(name)(S.scan_zip(data), 5)
            got = getattr(xw, name)(S.scan_zip(data), 5, native_scope=S.scope_in(monkeypatch, ""))
            assert got == want, (body, name)
            n += bool(want)
    assert n >= 5


# ── 2. 공유 문자열 칸만 남은 행의 승격 ───────────────────────────────────────

SI = [
    ("<si><t>글자</t></si>", True), ("<si><t/></si>", False), ("<si><t></t></si>", False), ("<si/>", False),
    ('<si><t xml:space="preserve"> </t></si>', True), ("<si><t>\n</t></si>", True), ("<si><t>&#32;</t></si>", True),
    ("<si><r><t>a</t></r><r><t/></r></si>", True), ("<si><r><rPr><b/></rPr><t/></r><r><t></t></r></si>", False),
    ('<si><t/><rPh sb="0" eb="1"><t>발음</t></rPh><phoneticPr fontId="1"/></si>', False),
    ("<si><t><![CDATA[x]]></t></si>", True), ("<si><t><![CDATA[]]></t></si>", False),
    ("<si><!--c--><t/></si>", False), ('<si><q:t xmlns:q="urn:q">x</q:t></si>', False),
]


def _sst(items, prefix=""):
    if prefix:
        items = [i.replace("</", "</%s:" % prefix).replace("<", "<%s:" % prefix).replace("<%s:/" % prefix, "</")
                 for i in items]
        return '<{0}:sst xmlns:{0}="{1}">{2}</{0}:sst>'.format(prefix, S.MAIN, "".join(items))
    return '<sst xmlns="%s">%s</sst>' % (S.MAIN, "".join(items))


def _book_with_sst(path, body, sst):
    m = S.workbook_members([S.sheet(body)])
    if sst is not None:
        m["xl/sharedStrings.xml"] = sst
    path.write_bytes(S.zip_bytes(m))
    return str(path)


def _promote_both(monkeypatch, path, patches, mode="", deletes=(), insert_rows=None):
    scope = S.scope_in(monkeypatch, mode)
    a = xw._promote_empty_cols_to_delete(dict(patches), set(deletes), path, "Sheet1", insert_rows,
                                         native_scope=scope)
    b = xw._promote_empty_cols_to_delete_py(dict(patches), set(deletes), path, "Sheet1", insert_rows)
    return a, b, S.counts(scope, "promote")


@pytest.mark.parametrize("i", range(len(SI)))
def test_promotion_reads_the_shared_text(i, tmp_path, monkeypatch):
    S.need_native()
    body = _row('<c r="A1"><v>1</v></c><c r="B1" t="s"><v>%d</v></c>' % i) + _row('<c r="A2"><v>2</v></c>', 2)
    p = _book_with_sst(tmp_path / "s.xlsx", body, _sst([x for x, _ in SI]))
    a, b, c = _promote_both(monkeypatch, p, {"A1": ""}, "strict")     # v237: strict 에서 N1.sst 로 실패
    assert a == b and c["completions"] == 1
    assert a[1] == (set() if SI[i][1] else {1}), SI[i]


def test_promotion_with_prefixed_shared_strings(tmp_path, monkeypatch):
    S.need_native()
    body = _row('<c r="A1"><v>1</v></c><c r="B1" t="s"><v>1</v></c>') + _row('<c r="A2" t="s"><v>0</v></c>', 2)
    p = _book_with_sst(tmp_path / "s.xlsx", body, _sst(["<si><t>a</t></si>", "<si><t></t></si>"], "x"))
    a, b, c = _promote_both(monkeypatch, p, {"A1": ""})
    assert a == b and a[1] == {1} and c["completions"] == 1


# 번호 글자 → 네이티브가 스스로 끝내는가. 나머지는 파이썬 int() 의 몫이라 거절한다.
INDEX = [("1", True), ("0", True), ("99", True), ("999999999", True), ("4294967297", False), ("01", False), (" 1", False),
         ("1 ", False), ("+1", False), ("-1", False), ("1_0", False), ("1.0", False), ("x", False),
         ("&#49;", False), ("١", False), ("\r\n1", False)]


@pytest.mark.parametrize("sst", ["normal", "empty", "missing", "broken"])
@pytest.mark.parametrize("raw, native_ok", INDEX, ids=range(len(INDEX)))
def test_promotion_with_odd_indexes(raw, native_ok, sst, tmp_path, monkeypatch):
    S.need_native()
    table = {"normal": _sst(["<si><t>a</t></si>", "<si><t/></si>"]), "empty": _sst([]), "missing": None,
             "broken": "<sst"}[sst]
    body = _row('<c r="A1"><v>1</v></c><c r="B1" t="s"><v>%s</v></c>' % raw) + _row('<c r="C2"/>', 2)
    p = _book_with_sst(tmp_path / "s.xlsx", body, table)
    a, b, c = _promote_both(monkeypatch, p, {"A1": ""})
    assert a == b, (raw, sst)
    assert (c["completions"] == 1) if native_ok else (c["refused"] == {"N1.sst": 1}), c
    if sst != "normal":
        assert a[1] == set()                   # 글자를 모르면 지우지 않는다


def test_shared_strings_are_read_only_when_a_row_needs_them(tmp_path, monkeypatch):
    S.need_native()
    body = _row('<c r="A1"><v>1</v></c><c r="B1" t="s"><v>0</v></c>') + _row(
        '<c r="A2"><v>1</v></c><c r="B2"><v>7</v></c><c r="C2" t="s"><v>0</v></c>', 2)
    p = _book_with_sst(tmp_path / "s.xlsx", body, _sst(["<si><t/></si>"]))
    real, n = xw._shared_strings_of, []
    monkeypatch.setattr(xw, "_shared_strings_of", lambda path: n.append(1) or real(path))
    scope = S.scope_in(monkeypatch, "strict")
    for patches, reads, rows in (({"A2": ""}, 0, set()), ({"A1": "v"}, 0, set()), ({"A1": "", "B1": ""}, 0, {1}),
                                 ({"A1": "", "A2": ""}, 1, {1})):
        del n[:]
        got = xw._promote_empty_cols_to_delete(patches, set(), p, "Sheet1", native_scope=scope)
        assert (len(n), got[1]) == (reads, rows), patches


def test_promotion_random_equals_python(tmp_path, monkeypatch):
    S.need_native()
    rng = random.Random(238)
    items = [x for x, _ in SI]
    done = 0
    for n in range(250):
        body = ""
        for r in range(1, 7):
            cells = ""
            for c in range(1, 6):
                ref = "%s%d" % (S.col_letter(c), r)
                k = rng.randint(0, 6)
                cells += ["", '<c r="%s"/>' % ref, '<c r="%s"><v>1</v></c>' % ref,
                          '<c r="%s"><f>X</f><v></v></c>' % ref,
                          '<c r="%s" t="s"><f>X</f><v>1</v></c>' % ref][k] if k < 5 else (
                              '<c r="%s" t="s"><v>%d</v></c>' % (ref, rng.randint(0, len(items) + 1)))
            body += _row(cells, r)
        p = _book_with_sst(tmp_path / ("r%d.xlsx" % n), body, _sst(items) if rng.random() < .9 else None)
        patches = {"%s%d" % (S.col_letter(rng.randint(1, 6)), rng.randint(1, 7)): rng.choice(["", "", "", "v"])
                   for _ in range(rng.randint(1, 9))}
        ins = [[(rng.randint(0, 5), "n")]] if rng.random() < .3 else None
        a, b, c = _promote_both(monkeypatch, p, patches, "strict", {rng.randint(1, 7)}, ins)
        assert a == b, (body, patches)
        done += c["completions"]
    assert done == 250


# ── 3. 소스 칸 읽기 한 번 ─────────────────────────────────────────────────────

def _zip_of(xml):
    return zipfile.ZipFile(io.BytesIO(S.zip_bytes(S.workbook_members([xml]))))


def _cells_both(monkeypatch, xml, refs, mode=""):
    scope = S.scope_in(monkeypatch, mode)
    with _zip_of(xml) as z:
        want = S.v237_source_cells(z, "Sheet1", refs)
        assert xw._read_source_cells_py(z, "Sheet1", refs) == want
        assert xw._SourceCells(scope).read(z, "Sheet1", refs) == want
    return S.counts(scope, "cell_styles")


def _every_kind():
    """종류 × 수식 유무 × 저장값 × 서식 번호 전부가 든 시트와 그 좌표들."""
    ts = [None, "", "n", "s", "str", "inlineStr", "b", "e", "d", "N", "x", " n"]
    fs = ["", "<f>A2</f>", "<f/>", '<f t="shared" si="0" ref="A1:Z99"> </f>']
    vs = ["", "<v/>", "<v></v>", "<v>1</v>", "<v> </v>", "<v>1.50E+3</v>", "<v>#N/A</v>", "<v>2026-12-21T00:00:00</v>",
          "<v>글자</v>"]
    iss = ["", "<is><t>x</t></is>", '<is><r><t xml:space="preserve"> x</t></r></is>']
    ss = ["", ' s="3"', ' s=""', ' s="x"', ' s=" +1_2 "', ' s="-1"', ' s="99999999999999999999"']
    combos = list(itertools.product(ts, fs, vs, iss))
    body, refs = "", set()
    for i, (t, f, v, is_) in enumerate(combos):
        for j, s in enumerate(ss):
            ref = "%s%d" % (S.col_letter(j + 1), i + 1)
            body += ("" if j else '<row r="%d">' % (i + 1)) + '<c r="%s"%s%s>%s%s%s</c>' % (
                ref, s, "" if t is None else ' t="%s"' % t, f, v, is_)
            refs.add(ref)
        body += "</row>"
    return S.sheet(body), refs


def test_source_cells_every_kind_in_python():
    xml, refs = _every_kind()
    with _zip_of(xml) as z:
        assert xw._read_source_cells_py(z, "Sheet1", refs) == S.v237_source_cells(z, "Sheet1", refs)


def test_source_cells_every_kind_in_native(monkeypatch):
    S.need_native()
    assert _cells_both(monkeypatch, *_every_kind(), "strict")["completions"] == 1


# 값에 참조나 CR 이 있으면 네이티브가 푼 글자를 확신하지 못한다 → 거절하고 파이썬이 읽는다
ODD_CELLS = [
    ('<c r="A1"><v>&#49;</v></c>', {"N4.value_form": 1}), ('<c r="A1"><v>1\r</v></c>', {"N4.value_form": 1}),
    ('<c r="A1" t="e"><v>#N&#47;A</v></c>', {"N4.value_form": 1}),
    ('<c r="A1" t="str"><f>X</f><v>a&amp;b\r\n</v></c>', None),            # 글자 칸은 저장값을 쓰지 않는다
    ('<c r="A1" t="s"><v>&#49;</v></c>', None),
    ('<c r="A1" s="&#51;"><v>1</v></c>', {"N4.style_reference": 1}),
    ('<c r="A1"><v><![CDATA[1]]></v></c>', {"W2.markup": 1}),
    ('<c r="A1"><v>1<!--c-->2</v></c>', "refused"), ('<c r="A1"><v>1</v><v>2</v></c>', "refused"),
    ('<c r="A1" s="1"/><c r="A1" s="x"><v>2</v></c>', "refused"),          # 같은 좌표 두 번
    ('<c r="A1" s="1"><v>2</v></c><c r="A1" t="s"><v>2</v></c>', "refused"),
    ('<c r="A1" s="1"><v>2</v></c><c r="A1"/>', "refused"),
    ('<q:c xmlns:q="urn:q" r="A1" s="1"><v>2</v></q:c>', "refused"),
    ('<c r="A1" xmlns:q="urn:q" q:t="b" q:s="9" s="1"><v>1</v></c>', "refused"),
    ('<c s="1"><v>1</v></c><c r="A1"><v>2</v></c>', "refused"),
    ('<c r="A1"><is><rPh sb="0" eb="1"><t>발음</t></rPh></is></c>', None),
]


@pytest.mark.parametrize("cell, how", ODD_CELLS, ids=range(len(ODD_CELLS)))
def test_source_cells_boundaries_equal_v237(cell, how, monkeypatch):
    S.need_native()
    c = _cells_both(monkeypatch, S.sheet(_row(cell)), {"A1", "B1", "A01", "a1", "", "ZZZZ1", "A1048577"})
    if how is None:
        assert c["completions"] == 1, c
    elif how == "refused":
        assert sum(c["refused"].values()) == 1, c
    else:
        assert c["refused"] == how, c


def test_source_cells_with_prefixed_sheet(monkeypatch):
    S.need_native()
    xml = ('<x:worksheet xmlns:x="%s"><x:sheetData><x:row r="2"><x:c r="B2" s="4"><x:f>A1</x:f><x:v>7</x:v></x:c>'
           '<x:c r="C2" t="s"><x:v>7</x:v></x:c></x:row></x:sheetData></x:worksheet>' % S.MAIN).encode()
    c = _cells_both(monkeypatch, xml, {"B2", "C2", "D2"}, "strict")
    assert c["completions"] == 1


def test_source_cells_random_equal_v237(monkeypatch):
    S.need_native()
    rng = random.Random(1)
    n = 0
    for _ in range(300):
        data = S.render(S.gen_clean(rng)).replace(b' s="1"', b' s="%d"' % rng.randint(0, 9))
        refs = {"%s%d" % (S.col_letter(rng.randint(1, 9)), rng.randint(1, 20)) for _ in range(rng.randint(1, 30))}
        n += _cells_both(monkeypatch, data, refs)["completions"]
    assert n > 250


@pytest.mark.parametrize("mode", ["0", "1", "strict"])
def test_the_source_sheet_is_opened_once_per_save(mode, tmp_path, monkeypatch):
    """v237 은 서식 번호와 값 종류를 따로 읽어 소스 시트를 두 번 풀고 두 번 파싱했다."""
    if mode != "0":
        S.need_native()
    monkeypatch.setenv("EXCELMERGE_NATIVE", mode)
    a, b = _spaced_pair(tmp_path)
    reads, real = [], zipfile.ZipFile.read

    def spy(self, name, *args):
        if self.filename == a and str(name).startswith("xl/worksheets/"):
            reads.append(name)
        return real(self, name, *args)
    from excelmerge import workers
    start = workers._write_patches_to_file

    def write(*args, **kw):
        with monkeypatch.context() as m:
            m.setattr(zipfile.ZipFile, "read", spy)
            return start(*args, **kw)
    monkeypatch.setattr(workers, "_write_patches_to_file", write)
    done, err = S.run_two_way(a, b, "Data")
    assert err == [] and done, err
    assert reads == ["xl/worksheets/sheet1.xml"], reads


def test_reader_reads_again_for_new_cells(monkeypatch):
    """3파일 병합에서 왼쪽 · 오른쪽이 같은 파일이면 좌표가 달라 다시 읽는다."""
    scope = S.scope_in(monkeypatch, "0")
    xml = S.sheet(_row('<c r="A1" s="1"><v>1</v></c><c r="B1" s="2"><v>2</v></c>'))
    with _zip_of(xml) as z:
        cells = xw._SourceCells(scope)
        assert cells.read(z, "Sheet1", {"A1"})[0] == {"A1": 1}
        assert cells.read(z, "Sheet1", {"B1"})[0] == {"B1": 2}
        assert cells.read(z, "Sheet1", {"A1"})[0] == {"A1": 1}


# ── 망가뜨린 시트로 세 가지를 함께 ────────────────────────────────────────────

def _check_mutants(seed, count):
    """네이티브가 답한 것(거절하지 않은 것)은 언제나 파이썬 · v237 고정 사본과 같다."""
    from excelmerge import native
    m = S.need_native()
    rng = random.Random(seed)
    sst = _sst([x for x, _ in SI])
    st = dict(space=0, cells=0, promote=0, lxml_rejected=0)
    scope = native.Scope("mutants", mode_value="auto")
    refs = frozenset("%s%d" % (S.col_letter(c), r) for c in range(1, 9) for r in range(1, 21))
    for data, desc in S.mutants(seed, count):
        if rng.random() < .6:
            data = data.replace(b"<t>", b'<t xml:space="preserve">').replace(
                b"<v>", rng.choice([b"<v>", b'<v xml:space="preserve">']))
        inside = m.g_classify(data) is None
        parses = S.lxml_parses(data)
        assert parses or not inside, (desc, data)
        st["lxml_rejected"] += not parses
        if inside and b"xml:space" in data:
            st["space"] += 1
            assert m.order_scan(data) or S.oracle("_sheet_order_mismatches")(S.scan_zip([data])) == [], data
            assert m.formula_scan(data) or S.oracle("_formula_mismatches")(S.scan_zip([data])) == [], data
        members = S.workbook_members([data])
        members["xl/sharedStrings.xml"] = sst
        book = io.BytesIO(S.zip_bytes(members))
        with zipfile.ZipFile(book) as z:
            cells = xw._SourceCells(scope)
            a, b = S.same_outcome(lambda: cells._read(z, "Sheet1", refs),
                                  lambda: S.v237_source_cells(z, "Sheet1", refs))
        assert a == b, (desc, data)
        patches = {r: rng.choice(["", "", "", "v"]) for r in rng.sample(sorted(refs), rng.randint(1, 40))}
        assert (xw._promote_empty_cols_to_delete(patches, set(), book, "Sheet1", native_scope=scope)
                == xw._promote_empty_cols_to_delete_py(patches, set(), book, "Sheet1")), (desc, data, patches)
    c = scope.counters()
    assert not c["cell_styles"]["error"] and not c["promote"]["error"]
    st["cells"], st["promote"] = c["cell_styles"]["completions"], c["promote"]["completions"]
    return st


def test_mutated_sheets_equal_python():
    import logging
    logging.disable(logging.CRITICAL)
    try:
        st = _check_mutants(238, 4000)
    finally:
        logging.disable(logging.NOTSET)
    assert min(st.values()) > 200, st            # 네 갈래가 모두 실제로 돌았다


# ── 옛 네이티브 모듈과 섞였을 때 ──────────────────────────────────────────────

def test_an_older_module_falls_back_to_python(tmp_path, monkeypatch):
    """v237 의 모듈(cell_facts 없음 · promote_scan 인자 3개)이 남아 있어도 결과는 파이썬과 같다."""
    m = S.need_native()
    from excelmerge import native
    old = types.SimpleNamespace(**{n: getattr(m, n) for n in dir(m) if not n.startswith("__") and n != "cell_facts"})
    old.promote_scan = lambda data, patches, deletes: m.promote_scan(data, patches, deletes)
    monkeypatch.setattr(native, "_DISCOVERY", native.Discovery("loaded", module=old, identity={}))
    body = _row('<c r="A1" s="2"><v>1</v></c><c r="B1" t="s"><v>0</v></c>')
    p = _book_with_sst(tmp_path / "s.xlsx", body, _sst(["<si><t/></si>"]))
    a, b, c = _promote_both(monkeypatch, p, {"A1": ""})
    assert a == b and a[1] == {1} and c["error"] == {"TypeError": 1}
    scope = S.scope_in(monkeypatch, "")
    with zipfile.ZipFile(p) as z:
        assert xw._SourceCells(scope).read(z, "Sheet1", {"A1"}) == S.v237_source_cells(z, "Sheet1", {"A1"})
        assert S.counts(scope, "cell_styles")["incompatible"] == 1
        with pytest.raises(native.NativeRequiredError):
            xw._SourceCells(S.scope_in(monkeypatch, "1")).read(z, "Sheet1", {"A1"})


def test_required_mode_failure_in_source_read_stops_the_save(tmp_path, monkeypatch):
    """값 종류 단계가 '필수 네이티브 실패' 를 경고로 삼키면 짐작한 종류로 저장된다 — 저장을 멈춘다."""
    S.need_native()
    from excelmerge import native
    monkeypatch.setenv("EXCELMERGE_NATIVE", "strict")
    a, b = _spaced_pair(tmp_path)
    before = open(b, "rb").read()

    def fail(self, *args):
        raise native.NativeRequiredError("native cell_styles 실패")
    monkeypatch.setattr(xw._SourceCells, "_read", fail)
    done, err = S.run_two_way(a, b, "Data")
    assert done == [] and len(err) == 1 and "native" in err[0]
    assert open(b, "rb").read() == before
