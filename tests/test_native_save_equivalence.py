# -*- coding: utf-8 -*-
"""S1 fast paths equal the Python oracles (design memo v4 sections 3.3, 3.4, 7.1; steps 4-5).

Per fixture the expected oracle outcome and the expected native outcome are stated in
native_s1_support (memo 7.1, R3-06). The mode-0 tests pin today's Python behaviour; the
native tests compare the public wrappers with the *_py oracles in auto, 1 and strict and
check the per-scope counters (memo 2.2: one attempt and one terminal outcome per member).
Synthetic data only.
"""
import io
import logging
import threading
import zipfile

import pytest

import native_s1_support as S
from excelmerge import xlsx_writer as xw

FIXTURES = S.scan_fixtures()
IDS = [f[0] for f in FIXTURES]
SCANS = (("_sheet_order_mismatches", "order_scan", 0), ("_formula_mismatches", "formula_scan", 1))


def _first_not_sure(m, op, sheets):
    fn = getattr(m, op)
    for i, s in enumerate(sheets):
        if fn(s) is not None:
            return i
    return None


# ── N2 / N3: mode 0 pins the oracle ─────────────────────────────────────────

@pytest.mark.parametrize("fx", FIXTURES, ids=IDS)
def test_scan_public_names_mode0_equal_oracle(fx, monkeypatch):
    monkeypatch.setenv("EXCELMERGE_NATIVE", "0")
    fid, sheets, limit, _o, _n = fx
    for name, _op, _k in SCANS:
        pub = getattr(xw, name)
        a, b = S.same_outcome(lambda: pub(S.scan_zip(sheets), limit),
                              lambda: S.oracle(name)(S.scan_zip(sheets), limit))
        assert a == b, (fid, name)


# ── N2 / N3: native through the wrappers ────────────────────────────────────

@pytest.mark.parametrize("mode", ["", "1"])
@pytest.mark.parametrize("fx", FIXTURES, ids=IDS)
def test_scan_wrapper_equals_oracle_and_counts(fx, mode, monkeypatch):
    """auto and 1: the wrapper's result or exception equals the oracle's; counters show
    one attempt per member up to the first NOT_SURE, which is the one refusal."""
    m = S.need_native()
    fid, sheets, limit, _o, exp_native = fx
    for name, op, k in SCANS:
        scope = S.scope_in(monkeypatch, mode)
        pub = getattr(xw, name)
        a, b = S.same_outcome(lambda: pub(S.scan_zip(sheets), limit, native_scope=scope),
                              lambda: S.oracle(name)(S.scan_zip(sheets), limit))
        assert a == b, (fid, name, a, b)
        c = S.counts(scope, op)
        exp = exp_native[k]
        if exp.startswith("bypass:"):
            assert c["attempts"] == 0 and c["bypass"] == {exp[7:]: 1}, (fid, op, c)
            continue
        first = _first_not_sure(m, op, sheets)
        if exp == "CLEAN":
            assert first is None
            S.assert_exact(scope, op, len(sheets))
        else:
            assert first is not None, (fid, op)
            assert c["attempts"] == first + 1 and c["completions"] == first, (fid, op, c)
            assert sum(c["refused"].values()) == 1 and not c["error"], (fid, op, c)


@pytest.mark.parametrize("fx", [f for f in FIXTURES if "CLEAN" in f[4]],
                         ids=[f[0] for f in FIXTURES if "CLEAN" in f[4]])
def test_scan_strict_on_supported(fx, monkeypatch):
    """strict is the mandatory gate: CLEAN fixtures complete natively, exact counts."""
    S.need_native()
    fid, sheets, limit, _o, exp_native = fx
    for name, op, k in SCANS:
        if exp_native[k] != "CLEAN":
            continue
        scope = S.scope_in(monkeypatch, "strict")
        assert getattr(xw, name)(S.scan_zip(sheets), limit, native_scope=scope) == []
        S.assert_exact(scope, op, len(sheets))


@pytest.mark.parametrize("fx", [f for f in FIXTURES if "NOT_SURE" in f[4]],
                         ids=[f[0] for f in FIXTURES if "NOT_SURE" in f[4]])
def test_scan_strict_refusal_raises(fx, monkeypatch):
    m = S.need_native()
    native = S.need_ports()
    fid, sheets, limit, _o, exp_native = fx
    for name, op, k in SCANS:
        if exp_native[k] != "NOT_SURE":
            continue
        scope = S.scope_in(monkeypatch, "strict")
        with pytest.raises(native.NativeRequiredError):
            getattr(xw, name)(S.scan_zip(sheets), limit, native_scope=scope)
        c = S.counts(scope, op)
        assert sum(c["refused"].values()) == 1 and not c["bypass"], (fid, op, c)
        assert c["attempts"] == _first_not_sure(m, op, sheets) + 1


def test_scan_mode0_bypass_off(monkeypatch):
    S.need_ports()
    scope = S.scope_in(monkeypatch, "0")
    z = S.scan_zip([S.sheet('<row r="1"/>')])
    assert xw._sheet_order_mismatches(z, native_scope=scope) == []
    c = S.counts(scope, "order_scan")
    assert c["attempts"] == 0 and c["bypass"] == {"off": 1}


def _crc_broken(sheets):
    raw = bytearray(S.zip_bytes({"xl/worksheets/sheet%d.xml" % (i + 1): s
                                 for i, s in enumerate(sheets)}))
    i = raw.find(b"<row")                          # stored: flip a payload byte
    raw[i + 1] = ord("R")
    return bytes(raw)


@pytest.mark.parametrize("name, op", [("_sheet_order_mismatches", "order_scan"),
                                      ("_formula_mismatches", "formula_scan")])
def test_crc_broken_member_strict_is_bypass_io(name, op, monkeypatch):
    """A genuine ZIP read error is not a native failure: bypass io, the oracle raises the
    ZIP error (not NativeRequiredError), no attempt for that member (R3-02)."""
    S.need_native()
    native = S.need_ports()
    data = _crc_broken([S.sheet('<row r="1"><c r="A1"><v>1</v></c></row>')])
    scope = S.scope_in(monkeypatch, "strict")
    with pytest.raises(zipfile.BadZipFile) as ei:
        getattr(xw, name)(io.BytesIO(data), native_scope=scope)
    assert not isinstance(ei.value, native.NativeRequiredError)
    c = S.counts(scope, op)
    assert c["attempts"] == 0 and c["bypass"] == {"io": 1}


class _RecordingZip(zipfile.ZipFile):
    reads = []

    def read(self, name, pwd=None):
        _RecordingZip.reads.append(name)
        return super().read(name, pwd)


def test_limit0_clean_shared_first_never_reads_sheet2(monkeypatch):
    """R3-04: at limit 0 the oracle stops after a clean shared group in sheet 1; the
    wrapper takes the limit_nonpositive bypass and sheet 2 is never read."""
    S.need_ports()
    fx = {f[0]: f for f in FIXTURES}["limit0_clean_shared_first"]
    scope = S.scope_in(monkeypatch, "strict")
    _RecordingZip.reads = []
    monkeypatch.setattr(xw.zipfile, "ZipFile", _RecordingZip)
    assert xw._formula_mismatches(S.scan_zip(fx[1]), 0, native_scope=scope) == []
    assert "xl/worksheets/sheet2.xml" not in _RecordingZip.reads
    c = S.counts(scope, "formula_scan")
    assert c["attempts"] == 0 and c["bypass"] == {"limit_nonpositive": 1}


def test_exact_dispatch_counts_three_sheets_through_writer(tmp_path, monkeypatch):
    """R3-05: a clean 3-worksheet file, one write: order and formula = 3 each, promote = 1."""
    S.need_native()
    sheets = [S.sheet('<row r="1"><c r="A1" t="inlineStr"><is><t>k</t></is></c>'
                      '<c r="B1"><v>%d</v></c></row>' % i) for i in range(3)]
    p = S.write_workbook(tmp_path / "three.xlsx", sheets)
    scope = S.scope_in(monkeypatch, "strict")
    patches, dels, cols = xw._promote_empty_cols_to_delete({"B1": "9"}, set(), p, "Sheet1",
                                                           native_scope=scope)
    xw._write_patches_to_file(p, patches, [], dels, cols, "Sheet1", native_scope=scope)
    S.assert_exact(scope, "promote", 1)
    S.assert_exact(scope, "order_scan", 3)
    S.assert_exact(scope, "formula_scan", 3)


def test_structural_problems_equal_in_modes_0_and_1(tmp_path, monkeypatch):
    import merge_check
    for i, body in enumerate(['<row r="1"><c r="A1"><v>1</v></c></row>',
                              '<row r="2"/><row r="1"/>',
                              '<row r="1"><c r="A1"><f t="shared" si="0"/></c></row>']):
        p = S.write_workbook(tmp_path / ("s%d.xlsx" % i), [S.sheet(body)])
        monkeypatch.setenv("EXCELMERGE_NATIVE", "0")
        a = S.same_outcome(lambda: merge_check.structural_problems(p), lambda: None)[0]
        if S.native_s1() is None:
            continue
        monkeypatch.setenv("EXCELMERGE_NATIVE", "1")
        b = S.same_outcome(lambda: merge_check.structural_problems(p), lambda: None)[0]
        assert a == b, body


# ── N1 ───────────────────────────────────────────────────────────────────────

_N1_SHEET = S.sheet(
    '<row r="1"><c r="A1"><v>x</v></c><c r="B1"><f>VLOOKUP(1)</f><v></v></c></row>'
    '<row r="2"><c r="A2"><v>k</v></c><c r="B2"><v>m</v></c></row>')
_N1_COLS = S.sheet(
    '<row r="1"><c r="A1"><v>h</v></c><c r="B1"><v>h2</v></c></row>'
    '<row r="2"><c r="A2"><v>x</v></c><c r="B2"><v>y</v></c></row>')
_N1_RICH = S.sheet('<row r="1"><c r="A1"><v>x</v></c><c r="B1" t="inlineStr"><is><r><t>vis</t>'
                   '</r></is></c></row>')

# (id, sheet, patches, delete_row_nums, insert_rows, expected oracle result, native outcome)
N1_FIXTURES = [
    ("predeleted_row_keeps_patch", _N1_SHEET, {"A1": ""}, {1}, None,
     ({"A1": ""}, {1}, set()), "completion"),
    ("promote_formula_with_empty_value", _N1_SHEET, {"A1": ""}, set(), None,
     ({}, {1}, set()), "completion"),
    ("empty_column", _N1_COLS, {"B1": "", "B2": ""}, set(), None,
     ({"B1": "", "B2": ""}, set(), {"B"}), "completion"),
    ("empty_column_filled_by_insert", _N1_COLS, {"B1": "", "B2": ""}, set(), [[(1, "new")]],
     ({"B1": "", "B2": ""}, set(), set()), "completion"),
    # 2026-12-21 검수: 서식 조각(<is><r><t>)의 글자는 화면(로더)에 보인다 — 예전 기대값
    # ({}, {1}) 은 'vis' 가 든 행을 빈 행으로 보고 지웠다(데이터 손실). 이제 값으로 센다.
    ("rich_text_run_text_is_a_value", _N1_RICH, {"A1": ""}, set(), None,
     ({"A1": ""}, set(), {"A"}), "completion"),
    ("value_patch_no_promotion", _N1_SHEET, {"A2": "new"}, set(), None,
     ({"A2": "new"}, set(), set()), "completion"),
    ("prefix_patch_ref", _N1_SHEET, {"A1x": ""}, set(), None, None, "NOT_SURE"),
    ("non_str_patch_value", _N1_SHEET, {"A1": None}, set(), None, None, "NOT_SURE"),
    # V3-01: the oracle cannot parse these (same objects back, one warning); native refuses
    ("v3_xml_id_invalid", S.V3_INVALID_ID, {"A1": ""}, set(), None, "same_objects", "NOT_SURE"),
    ("v3_xml_id_duplicate", S.V3_DUPLICATE_ID, {"A1": ""}, set(), None, "same_objects", "NOT_SURE"),
    ("v3_xml_id_valid", S._V3_PREFIX + b'<row r="1" xml:id="ok"><c r="A1"><v>x</v></c></row>' + S._V3_SUFFIX,
     {"A1": ""}, set(), None, ({}, {1}, set()), "NOT_SURE"),
    ("v3_rpr_text", S.sheet('<row r="1"><c r="A1"><v>x</v></c><c r="B1" t="inlineStr"><is><r><rPr>'
                            '<b> </b></rPr><t>y</t></r></is></c></row>'), {"A1": ""}, set(), None,
     ({"A1": ""}, set(), {"A"}), "NOT_SURE"),   # run 글자 'y' 는 값(위 rich_text 와 같은 이유)
    # V4-01: oversized structural whitespace (V3-02) in the N1 matrix; the oracle promotes
    ("v3_ws_over", S.sheet('<row r="1"><c r="A1"><v>x</v></c></row>' + " " * ((1 << 20) + 1)),
     {"A1": ""}, set(), None, ({}, {1}, set()), "NOT_SURE"),
    ("v3_ws_over_in_row", S.sheet('<row r="1">' + " " * ((1 << 20) + 1) + '<c r="A1"><v>x</v></c></row>'),
     {"A1": ""}, set(), None, ({}, {1}, set()), "NOT_SURE"),
    # EM-10: CR-only text stays non-empty for the oracle (CR -> LF), so no promotion
    ("em10_cr_only_value", S.sheet('<row r="1"><c r="A1"><v>x</v></c><c r="B1"><v>\r</v></c></row>'),
     {"A1": ""}, set(), None, ({"A1": ""}, set(), {"A"}), "completion"),
    ("em10_crlf_only_inline", S.sheet('<row r="1"><c r="A1"><v>x</v></c><c r="B1" t="inlineStr"><is><t>\r\n</t>'
                                      '</is></c></row>'), {"A1": ""}, set(), None, ({"A1": ""}, set(), {"A"}), "completion"),
    ("em10_cr_formula_text", S.sheet('<row r="1"><c r="A1"><v>x</v></c></row><row r="2"><c r="B2"><f>\r</f><v></v></c>'
                                     '</row>'), {"A1": "", "B2": ""}, set(), None, ({}, {1, 2}, set()), "completion"),
    ("row_r_x_invalid_insert_col",
     S.sheet('<row r="x"><c r="A1"><v>1</v></c></row>'), {"A1": ""}, set(), [[(-5, "v")]],
     "same_objects", "NOT_SURE"),
]
N1_IDS = [f[0] for f in N1_FIXTURES]


def _n1_call(fn, p, fx, **kw):
    _fid, _s, patches, dels, ins, _e, _n = fx
    return fn(patches, dels, p, "Sheet1", insert_rows=ins, **kw)


@pytest.mark.parametrize("fx", N1_FIXTURES, ids=N1_IDS)
def test_n1_oracle_mode0(fx, tmp_path, monkeypatch, caplog):
    monkeypatch.setenv("EXCELMERGE_NATIVE", "0")
    p = S.write_workbook(tmp_path / "n1.xlsx", [fx[1]])
    patches, dels = fx[2], fx[3]
    with caplog.at_level(logging.WARNING):
        got = _n1_call(xw._promote_empty_cols_to_delete, p, fx)
    if fx[5] == "same_objects":
        # R2-03: one warning, the same objects back, no ValueError for the bad insert column
        assert got[0] is patches and got[1] is dels and got[2] == set()
        assert len([r for r in caplog.records if r.levelno == logging.WARNING]) == 1
    elif fx[5] is not None:
        assert got == fx[5]
    else:
        assert got == _n1_call(S.oracle("_promote_empty_cols_to_delete"), p, fx)


@pytest.mark.parametrize("mode", ["", "1"])
@pytest.mark.parametrize("fx", N1_FIXTURES, ids=N1_IDS)
def test_n1_wrapper_equals_oracle(fx, mode, tmp_path, monkeypatch, caplog):
    S.need_native()
    p = S.write_workbook(tmp_path / "n1.xlsx", [fx[1]])
    scope = S.scope_in(monkeypatch, mode)
    with caplog.at_level(logging.WARNING):
        a = _n1_call(xw._promote_empty_cols_to_delete, p, fx, native_scope=scope)
    n_warn = len([r for r in caplog.records if r.levelno == logging.WARNING])
    caplog.clear()
    with caplog.at_level(logging.WARNING):
        b = _n1_call(S.oracle("_promote_empty_cols_to_delete"), p, fx)
    assert a == b
    assert n_warn == len([r for r in caplog.records if r.levelno == logging.WARNING])
    if fx[5] == "same_objects":
        assert a[0] is fx[2] and a[1] is fx[3]
    c = S.counts(scope, "promote")
    if fx[6] == "completion":
        S.assert_exact(scope, "promote", 1)
    else:
        assert c["attempts"] == 1 and sum(c["refused"].values()) == 1, c


@pytest.mark.parametrize("fx", [f for f in N1_FIXTURES if f[6] == "completion"],
                         ids=[f[0] for f in N1_FIXTURES if f[6] == "completion"])
def test_n1_strict_supported(fx, tmp_path, monkeypatch):
    """R3-06: the predeleted-row case (and every supported N1 case) completes in strict."""
    S.need_native()
    p = S.write_workbook(tmp_path / "n1.xlsx", [fx[1]])
    scope = S.scope_in(monkeypatch, "strict")
    assert _n1_call(xw._promote_empty_cols_to_delete, p, fx, native_scope=scope) == fx[5]
    S.assert_exact(scope, "promote", 1)


@pytest.mark.parametrize("fx", [f for f in N1_FIXTURES if f[6] == "NOT_SURE"],
                         ids=[f[0] for f in N1_FIXTURES if f[6] == "NOT_SURE"])
def test_n1_strict_refusal_raises(fx, tmp_path, monkeypatch):
    S.need_native()
    native = S.need_ports()
    p = S.write_workbook(tmp_path / "n1.xlsx", [fx[1]])
    scope = S.scope_in(monkeypatch, "strict")
    with pytest.raises(native.NativeRequiredError):
        _n1_call(xw._promote_empty_cols_to_delete, p, fx, native_scope=scope)


def test_n1_early_returns_keep_identity(tmp_path, monkeypatch):
    S.need_ports()
    scope = S.scope_in(monkeypatch, "strict")
    patches, dels = {"A1": ""}, {3}
    got = xw._promote_empty_cols_to_delete(patches, dels, None, native_scope=scope)
    assert got[0] is patches and got[1] is dels and got[2] == set()
    # wrapper I/O failure (missing file) -> the oracle runs and returns the same objects
    got = xw._promote_empty_cols_to_delete(patches, dels, str(tmp_path / "nope.xlsx"),
                                           native_scope=scope)
    assert got[0] is patches and got[1] is dels
    c = S.counts(scope, "promote")
    assert c["attempts"] == 0


def test_n1_random_patch_sets_equal_oracle(tmp_path, monkeypatch):
    """P-NFC for N1 on generated sheets with random small patch sets (auto)."""
    import random
    S.need_native()
    rng = random.Random(7)
    done = 0
    for i in range(300):
        model = S.gen_clean(rng)
        data = S.render(model)
        p = S.write_workbook(tmp_path / ("r%d.xlsx" % i), [data])
        refs = ["%s%d" % (S.col_letter(rng.randint(1, 8)), rng.randint(1, 12))
                for _ in range(rng.randint(0, 6))]
        patches = {r: rng.choice(["", "", "v", "=A1"]) for r in refs}
        dels = set(rng.sample(range(1, 12), rng.randint(0, 2)))
        ins = [[(rng.randint(0, 8), rng.choice(["", "n"]))]] if rng.random() < 0.3 else None
        scope = S.scope_in(monkeypatch, "")
        a = xw._promote_empty_cols_to_delete(patches, dels, p, "Sheet1", insert_rows=ins,
                                             native_scope=scope)
        b = S.oracle("_promote_empty_cols_to_delete")(patches, dels, p, "Sheet1",
                                                      insert_rows=ins)
        assert a == b, (data, patches, dels, ins)
        done += S.counts(scope, "promote")["completions"]
    assert done > 250        # the fast path must actually run


# ── threads and the detached-interval marker ─────────────────────────────────

def test_concurrent_scans_equal_serial(tmp_path, monkeypatch):
    """memo 2.5: 4 threads on 4 files; results and counters equal the serial run."""
    S.need_native()
    import random
    rng = random.Random(11)
    paths = [S.write_workbook(tmp_path / ("c%d.xlsx" % i), [S.render(S.gen_clean(rng))
                                                            for _ in range(2)])
             for i in range(4)]

    def work(p, scope):
        return (xw._sheet_order_mismatches(p, native_scope=scope),
                xw._formula_mismatches(p, native_scope=scope))

    serial = []
    for p in paths:
        sc = S.scope_in(monkeypatch, "strict")
        serial.append((work(p, sc), sc.counters()))
    scopes = [S.scope_in(monkeypatch, "strict") for _ in paths]
    out = [None] * 4
    ts = [threading.Thread(target=lambda i=i: out.__setitem__(i, work(paths[i], scopes[i])))
          for i in range(4)]
    for t in ts:
        t.start()
    for t in ts:
        t.join()
    for i in range(4):
        assert out[i] == serial[i][0]
        assert scopes[i].counters() == serial[i][1]


def test_marker_heartbeat_during_real_scan():
    """R3-03 at step 4: the scan marker is observed by another Python thread only while
    the real parser runs detached (test-hooks build)."""
    m = S.need_native()
    if not hasattr(m, "scan_active"):
        pytest.skip("scan marker only in the test-hooks build")
    big = S.sheet("".join('<row r="%d"><c r="A%d"><f>A1+%d</f><v>1</v></c></row>' % (i, i, i)
                          for i in range(1, 200_001)))
    ready, stop, seen = threading.Event(), threading.Event(), [0]

    def beat():
        ready.set()
        while not stop.is_set():
            if m.scan_active():
                seen[0] += 1

    t = threading.Thread(target=beat)
    t.start()
    ready.wait()
    try:
        for _ in range(3):
            assert m.formula_scan(big) is None
    finally:
        stop.set()
        t.join()
    assert seen[0] >= 50, seen[0]
    assert not m.scan_active()



# ── V4-02: a patch key that cannot become a Rust string ───────────────────────

@pytest.mark.parametrize("mode", ["", "1", "strict"])
def test_v4_02_lone_surrogate_patch_key_is_refusal(mode, tmp_path, monkeypatch):
    """'A1' + U+D800 is NOT_SURE before conversion: auto and 1 replay the oracle with a
    refusal (no error counter); strict raises the documented NativeRequiredError."""
    S.need_native()
    native = S.need_ports()
    p = S.write_workbook(tmp_path / "n1.xlsx", [_N1_SHEET])
    key = "A1\ud800"
    scope = S.scope_in(monkeypatch, mode)
    if mode == "strict":
        with pytest.raises(native.NativeRequiredError):
            xw._promote_empty_cols_to_delete({key: ""}, set(), p, "Sheet1", native_scope=scope)
    else:
        a = xw._promote_empty_cols_to_delete({key: ""}, set(), p, "Sheet1", native_scope=scope)
        b = S.oracle("_promote_empty_cols_to_delete")({key: ""}, set(), p, "Sheet1")
        assert a == b
    c = S.counts(scope, "promote")
    assert c["attempts"] == 1 and c["refused"] == {"N1.patch_ref": 1}, c
    assert not c["error"] and c["completions"] == 0, c
