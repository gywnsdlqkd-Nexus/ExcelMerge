# -*- coding: utf-8 -*-
"""Read port, steps R3 and R4 (read design memo v2, sections 5.2-5.4; T1-T4).

R3 / T1: the float formatter (Python repr / str(int)) against CPython on pinned vectors,
bounded families and a fixed-seed 10^5 smoke. Not used by port A (A refuses number-text
comparisons, M.num_text); B needs it.
R4 / T2-T4: cell rules through the real Xlsx read (test-variant probe), every supported
cell's canonical text equal to _cell_to_str of the python-calamine value, every refused
zone with its code; named date fixtures in both date systems, the bounded half-millisecond
tie set, near-rollover and near-limit values, nine formats; geometry and sheet resolution.
Synthetic workbooks only.
"""
import math
import random
import struct

import pytest

from native_read_support import (
    DATE_XFS, err, fstr, istr, need_read_test_build, num, py_calamine_cells, py_text,
    styled_empty, write_book,
)

from excelmerge import loaders


# ── T1: float formatter ──────────────────────────────────────────────────────

def _check_float(m, v):
    want = py_text(v)
    try:
        got = m.float_text(v)
    except m.NativeUnsupported as e:
        code = e.args[0]
        if isinstance(want, tuple):                     # Python raises -> must be refused
            assert code == "F.nonfinite", (v, code)
            return "refused"
        if code == "F.digits":                          # nearest decimal does not round-trip
            return "refused_digits"
        assert code == "F.big_int" and v == int(v) and abs(v) >= 2.0 ** 63, (v, code, want)
        return "refused"
    assert got == want, (repr(v), got, want)
    return "ok"


def _neighbours(v, k=2):
    out = [v]
    lo = hi = v
    for _ in range(k):
        lo = math.nextafter(lo, -math.inf)
        hi = math.nextafter(hi, math.inf)
        out += [lo, hi]
    return out


PINNED = [0.0, -0.0, 0.1, 0.2, 0.3, 1 / 3, 2 / 3, 2.675, 1.005, 0.5, 1.5, 2.5, 1e-4, 1e-5, 1e-6, 1e-7,
          9.999999999999999e-05, 5e-324, 2.2250738585072014e-308, 2.225073858507201e-308,
          1.7976931348623157e308, 2.0 ** 53 - 1, 2.0 ** 53, 2.0 ** 53 + 2, 2.0 ** 63 - 1024, 2.0 ** 63,
          -2.0 ** 63, 2.0 ** 52 + 0.5, 4503599627370495.5, 123456789.123, 0.30000000000000004,
          1e15 + 0.3, 1e16, 9007199254740993.0, 45000.123456789, -45000.5, 1e22, 1e23,
          math.inf, -math.inf, math.nan]


def test_t1_pinned_vectors():
    m = need_read_test_build()
    vals = []
    for v in PINNED:
        vals += _neighbours(v) if math.isfinite(v) and v not in (1.7976931348623157e308,) else [v]
    res = [_check_float(m, v) for v in vals]
    assert res.count("ok") > 100


def test_t1_bounded_families():
    m = need_read_test_build()
    n_ok = 0
    for n in range(0, 9):
        d = 10.0 ** n
        for k in range(10 ** 4):
            for v in (k / d, -k / d):
                n_ok += _check_float(m, v) == "ok"
    for n in range(0, 61):
        d = 2.0 ** n
        for k in range(1, 2 ** 12, 2):
            n_ok += _check_float(m, k / d) == "ok"
    assert n_ok > 300000


def test_t1_random_bit_patterns_fixed_seed():
    m = need_read_test_build()
    rng = random.Random(20261214)
    n = 0
    while n < 100000:
        v = struct.unpack("<d", struct.pack("<Q", rng.getrandbits(64)))[0]
        if not math.isfinite(v):
            continue
        _check_float(m, v)
        n += 1


# ── R4: cells through the real read ──────────────────────────────────────────

def _probe_vs_python(m, p, sheet):
    names, rows = py_calamine_cells(p, sheet)
    _n, _t, nr, nc, cells = m.read_probe(str(p), sheet)
    assert (nr, nc) == (len(rows), len(rows[0]) if rows else 0)
    canon = {(r, c): (cls, ct) for r, c, _k, _n2, _t2, _f, cls, ct in cells}
    out = {"ok": 0, "refused": {}}
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            cls, ct = canon.get((i, j), ("Empty", ""))
            if ct.startswith("!"):
                out["refused"][ct[1:]] = out["refused"].get(ct[1:], 0) + 1
                assert cls == ct[1:]
                continue
            assert ct == py_text(v), (i, j, repr(v), ct)
            out["ok"] += 1
    return out


NAMED = {   # serial text -> refusal code (None = supported) for non-duration formats
    "45000": None, "45000.5": None, "45000.123456789": None, "0.5": None, "0.1234567": None,
    "0.25": None, "0": None, "1": None, "59": None, "60": None, "61": None, "1.75": None,
    "100.0000001": None, "0.001": None, "45000.99999999": None, "45001": None, "1.5": None, "2": None,
    "-1": "D.neg", "-0.5": "D.neg", "2958465": "D.range", "2958466": "D.range", "3000000": "D.range",
    "0.9999999999": "D.wrap", "0.99999999999999": "D.wrap", "0.0000000001": None,
    "1.0000000001": "D.midnight", "45000.0000000001": "D.midnight", "45000.9999999999": "D.midnight",
    "2958465.5": "D.range", "2958465.999999999": "D.range", "2949999.5": None,
}
NAMED_DUR = {"1.75": None, "0.25": None, "100.0000001": None, "0.99999999999": None, "1.0000000001": None,
             "1.5": None, "0": None, "-0.25": "D.dur_neg", "-1": "D.dur_neg", "2000000": "D.range",
             "1999999.5": None}


@pytest.mark.parametrize("date1904", [False, True])
def test_t3_named_date_fixtures(tmp_path, date1904):
    m = need_read_test_build()
    for fmt, xf in DATE_XFS.items():
        is_dur = fmt in ("46", "custom_dur")
        table = NAMED_DUR if is_dur else NAMED
        cells = [num(i, 0, v, s=xf) for i, v in enumerate(table)]
        p = write_book(tmp_path / ("n_%s_%d.xlsx" % (fmt, date1904)), [("S", cells)], date1904=date1904)
        _n, _t, _r, _c, got = m.read_probe(str(p), "S")
        by_row = {r: (cls, ct) for r, _c2, _k, _v, _t2, _f, cls, ct in got}
        for i, (v, code) in enumerate(table.items()):
            cls, ct = by_row[i]
            if code is None:
                assert not ct.startswith("!"), (fmt, v, cls, ct)
            else:
                assert ct == "!" + code, (fmt, v, cls, ct)
        out = _probe_vs_python(m, p, "S")
        assert out["ok"] > 0


def _tie_values(rng):
    """Half-millisecond boundaries: 200 days x 20 boundaries x offsets -2..+2 ULP."""
    vals = []
    days = [rng.randrange(1, 2950000) for _ in range(190)] + [1, 59, 60, 61, 366, 1461, 45000, 2958464,
                                                              2949999, 100]
    for d in days:
        for _ in range(20):
            ms = rng.randrange(0, 86400000)
            base = d + (ms + 0.5) / 86400000.0
            vals += [math.nextafter(math.nextafter(base, -math.inf), -math.inf),
                     math.nextafter(base, -math.inf), base, math.nextafter(base, math.inf),
                     math.nextafter(math.nextafter(base, math.inf), math.inf)]
    return vals


@pytest.mark.parametrize("date1904", [False, True])
def test_t3_half_millisecond_ties_nine_formats(tmp_path, date1904):
    m = need_read_test_build()
    rng = random.Random(4242 + date1904)
    vals = _tie_values(rng)
    assert len(vals) == 20000
    total_ok = 0
    for fmt, xf in DATE_XFS.items():
        cells = [num(i // 50, i % 50, repr(v), s=xf) for i, v in enumerate(vals)]
        p = write_book(tmp_path / ("t_%s.xlsx" % fmt), [("S", cells)], date1904=date1904)
        out = _probe_vs_python(m, p, "S")
        assert set(out["refused"]) <= {"D.midnight", "D.range", "D.wrap"}, out["refused"]
        total_ok += out["ok"]
    assert total_ok > 150000


def test_t3_near_rollover_wrap_and_limits(tmp_path):
    m = need_read_test_build()
    vals = []
    for d in (1, 45000, 2949998):
        for ms in (0, 1, 86399998, 86399999):
            base = d + ms / 86400000.0
            vals += [math.nextafter(base, -math.inf), base, math.nextafter(base, math.inf)]
    for base in (1.0 - 1 / 86400000.0, 1.0 - 0.5 / 86400000.0, 1.0):
        vals += [math.nextafter(base, -math.inf), base, math.nextafter(base, math.inf)]
    vals += [math.nextafter(2950000.0, -math.inf), 2950000.0]
    for date1904 in (False, True):
        for fmt, xf in DATE_XFS.items():
            cells = [num(i, 0, repr(v), s=xf) for i, v in enumerate(vals)]
            p = write_book(tmp_path / ("r_%s_%d.xlsx" % (fmt, date1904)), [("S", cells)], date1904=date1904)
            out = _probe_vs_python(m, p, "S")
            assert out["ok"] > 0


def test_t2_non_float_cells(tmp_path):
    """Strings (shared, inline, rich, t="str", empty, _x000D_, CR/LF, Korean, astral plane),
    bools, all seven error codes, empty <v>, style-only cells, formulas with and without
    cached values."""
    m = need_read_test_build()
    cells = [istr(0, 0, "가나다"), istr(0, 1, "\U0001F600 x"), istr(0, 2, "a_x000D_b"), istr(0, 3, "a\rb"),
             fstr(0, 4, "calc"), fstr(0, 5, ""), (0, 6, '<c r="G1" t="s"><v>0</v></c>'),
             (0, 7, '<c r="H1" t="s"><v>1</v></c>'), (0, 8, '<c r="I1" t="s"><v>2</v></c>')]
    for j, code in enumerate(["#DIV/0!", "#N/A", "#NAME?", "#NULL!", "#NUM!", "#REF!", "#VALUE!"]):
        cells.append(err(1, j, code))
    cells += [(2, 0, '<c r="A3" t="b"><v>1</v></c>'), (2, 1, '<c r="B3" t="b"><v>0</v></c>'),
              (2, 2, '<c r="C3"><v></v></c>'), styled_empty(2, 3), (2, 4, '<c r="E4"><f>1+1</f></c>'),
              (2, 5, '<c r="F3"><f>1+1</f><v>2</v></c>'), (2, 6, '<c r="G3" t="b"><f>TRUE()</f><v>1</v></c>')]
    p = write_book(tmp_path / "t2.xlsx", [("S", cells)], shared=["s", ["ri", "ch"], ""])
    out = _probe_vs_python(m, p, "S")
    assert out["refused"] == {} and out["ok"] > 20


# ── T4: geometry and names ───────────────────────────────────────────────────

def test_t4_geometry(tmp_path):
    m = need_read_test_build()
    p = write_book(tmp_path / "g.xlsx", [
        ("P5", [num(2, 2, "3"), styled_empty(4, 4), err(3, 5)]),        # start C3, end F4 -> 4 x 6
        ("TrailErr", [num(0, 0, "1"), err(0, 3)]),
        ("TrailEmptyText", [num(0, 0, "1"), fstr(5, 2, "")]),
        ("Lead", [num(4, 3, "1")]),
        ("Empty", []),
        ("StyleOnly", [styled_empty(3, 3)]),
    ])
    shapes = {}
    for sheet in ("P5", "TrailErr", "TrailEmptyText", "Lead", "Empty", "StyleOnly", None, "missing"):
        names, rows = py_calamine_cells(p, sheet)
        _n, _t, nr, nc, _c = m.read_probe(str(p), sheet)
        assert (nr, nc) == (len(rows), len(rows[0]) if rows else 0), sheet
        shapes[sheet] = (nr, nc)
        _probe_vs_python(m, p, sheet)
    assert shapes["P5"] == (4, 6) and shapes["TrailErr"] == (1, 4) and shapes["TrailEmptyText"] == (6, 3)
    assert shapes["Empty"] == (0, 0) and shapes["StyleOnly"] == (0, 0) and shapes["missing"] == (0, 0)


def test_t4_names_hidden_and_charts(tmp_path):
    m = need_read_test_build()
    p = write_book(tmp_path / "h.xlsx", [("Vis", [num(0, 0, "1")]), ("Hid", [num(0, 0, "2")]),
                                         ("HidChart", "chart"), ("A&B", [num(1, 1, "3")])],
                   states={"Hid": "hidden", "HidChart": "hidden"})
    names, _ = py_calamine_cells(p)
    nn = m.read_probe(str(p), "Vis")[0]
    assert nn == names == ["Vis", "Hid", "HidChart", "A&B"]
    assert loaders.list_sheet_names(p) == names
    for s in ("Vis", "Hid", "A&B"):
        _probe_vs_python(m, p, s)
    with pytest.raises(m.NativeUnsupported, match="R.chart"):
        m.read_probe(str(p), "HidChart")
