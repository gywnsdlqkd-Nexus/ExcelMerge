# -*- coding: utf-8 -*-
"""N4 — targeted read of the referenced source cells: styles and value kinds in one pass.

_read_source_cells_py(src_zip, sheet, refs) must equal the frozen v237 readers
(native_s1_support.v237_source_cells), including int() semantics, "last valid wins",
missing refs, missing sheets and exceptions. Through the real save paths, mode 0 and
modes 1 / strict must write byte-identical files. Synthetic data only.

v238: 서식 번호 읽기와 값 종류 읽기가 한 번(_SourceCells)으로 합쳐져, 예전 함수
(_read_source_cell_styles 등) 대신 합친 읽기를 v237 고정 사본과 대조한다.
"""
import io
import random
import zipfile

import pytest
from openpyxl.styles import Font, PatternFill

import native_s1_support as S
from excelmerge import xlsx_writer as xw

H = ["ID", "V", "W"]


def _members(data):
    """Member names, order and uncompressed bytes (the two runs build their inputs at
    different seconds, so zip header times differ; the content must not)."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        return [(i.filename, z.read(i.filename)) for i in z.infolist()]


def _zip(sheet_xml, extra=None):
    m = S.workbook_members([sheet_xml])
    m.update(extra or {})
    return zipfile.ZipFile(io.BytesIO(S.zip_bytes(m)))


def _both(z, sheet, refs):
    def run(fn):
        try:
            return ("ok", fn())
        except Exception as e:  # noqa: BLE001
            return ("raise", type(e).__name__, str(e))
    return (run(lambda: S.v237_source_cells(z, sheet, refs)),
            run(lambda: xw._read_source_cells_py(z, sheet, refs)))


def _spy_reads(monkeypatch, calls):
    real = xw._SourceCells._read

    def spy(self, z, sheet, refs):
        calls.append((self._scope.native_enabled(), sorted(refs)))
        return real(self, z, sheet, refs)
    monkeypatch.setattr(xw._SourceCells, "_read", spy)


CASES = [
    ("later_invalid_after_valid", '<row r="1"><c r="A1" s="3"/><c r="A1" s="x"/></row>', {"A1"}),
    ("last_valid_wins", '<row r="1"><c r="A1" s="3"/></row><row r="2"><c r="A1" s="7"/></row>', {"A1"}),
    ("int_semantics", '<row r="1"><c r="A1" s=" +0_1 "/><c r="B1" s="١٢"/>'
                      '<c r="C1" s="-4"/><c r="D1" s="99999999999999999999"/><c r="E1" s=""/></row>',
     {"A1", "B1", "C1", "D1", "E1"}),
    ("missing_requested", '<row r="1"><c r="A1" s="1"/></row>', {"Z9", "A1"}),
    ("empty_request", '<row r="1"><c r="A1" s="1"/></row>', set()),
    ("cell_without_r", '<row r="1"><c s="5"/><c r="" s="6"/><c r="B1" s="2"/></row>', {"", "B1"}),
    ("comments_and_odd_children", '<!--c--><row r="1"><!--d--><x r="A1" s="4"/><c r="B1" s="1"/></row>',
     {"A1", "B1"}),
    ("no_sheetdata", None, {"A1"}),
]


@pytest.mark.parametrize("cid, body, refs", CASES, ids=[c[0] for c in CASES])
@pytest.mark.parametrize("mode", ["0", "1", "strict"])
def test_targeted_read_equals_filtered_oracle(cid, body, refs, mode, monkeypatch):
    monkeypatch.setenv("EXCELMERGE_NATIVE", mode)
    xml = (S.DECL + S.ROOT_OPEN + b"</worksheet>") if body is None else S.sheet(body)
    a, b = _both(_zip(xml), "Sheet1", refs)
    assert a == b


def test_targeted_read_missing_sheet_and_malformed():
    z = _zip(S.sheet('<row r="1"><c r="A1" s="1"/></row>'))
    assert _both(z, "NoSuchSheet", {"A1"})[0] == _both(z, "NoSuchSheet", {"A1"})[1]
    assert _both(z, "NoSuchSheet", {"A1"})[0][0] == "raise"
    bad = zipfile.ZipFile(io.BytesIO(S.zip_bytes(dict(S.workbook_members([b"<worksheet>"])))))
    a, b = _both(bad, "Sheet1", {"A1"})
    assert a == b and a[0] == "raise" and a[1] == "XMLSyntaxError"


def test_targeted_read_random_sheets_equal_oracle():
    rng = random.Random(4)
    for _ in range(400):
        model = S.gen_clean(rng)
        data = S.render(model)
        # sprinkle s attributes, some invalid, some duplicated refs via a raw second row
        data = data.replace(b' s="1"', b' s="%d"' % rng.randint(0, 9))
        refs = {"%s%d" % (S.col_letter(rng.randint(1, 9)), rng.randint(1, 20))
                for _ in range(rng.randint(0, 8))}
        a, b = _both(_zip(data), "Sheet1", refs)
        assert a == b


def _styled_pair(tmp_path):
    def style_a(ws):
        ws["B2"].font = Font(bold=True)
        ws["C3"].fill = PatternFill("solid", fgColor="FFFF00")
        ws["B4"].font = Font(italic=True, color="FF0000")
    a = tmp_path / "a.xlsx"
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    for r in [H, [1, "x", "p"], [2, "y", "Q"], [3, "Z", "r"]]:
        ws.append(r)
    style_a(ws)
    wb.save(str(a))
    b = S.xlsx(tmp_path / "b.xlsx", {"Sheet1": [H, [1, "X", "p"], [2, "y", "q"], [3, "z", "r"]]})
    return str(a), b


@pytest.mark.parametrize("mode", ["1", "strict", "auto-fault"])
def test_two_way_style_save_identical_to_mode0(mode, tmp_path, monkeypatch):
    """A style-bearing two-way save writes the same bytes with the oracle (mode 0) and
    with the native style dispatcher (modes 1 / strict)."""
    if mode == "auto-fault":
        S.need_test_build()
        monkeypatch.setenv("EXCELMERGE_NATIVE_TEST_FAULT", "cell_styles:error")
        mode = "auto"
    calls = []
    _spy_reads(monkeypatch, calls)
    import shutil
    src = tmp_path / "src"
    src.mkdir()
    a0, b0 = _styled_pair(src)               # one set of inputs, copied per mode
    outs = {}
    for m in ("0", mode):
        if m != "0":
            S.need_plumbing()
            S.need_native()
        d = tmp_path / ("m" + m)
        d.mkdir()
        a, b = str(d / "a.xlsx"), str(d / "b.xlsx")
        shutil.copyfile(a0, a)
        shutil.copyfile(b0, b)
        monkeypatch.setenv("EXCELMERGE_NATIVE", m)
        done, err = S.run_two_way(a, b)
        assert err == [] and done, err
        outs[m] = open(b, "rb").read()
    assert outs["0"] == outs[mode]
    # 저장마다 소스를 한 번만 읽는다(서식 번호와 값 종류를 함께)
    assert [on for on, _ in calls] == [False, True]
    assert all(set(c) <= {"B2", "C3", "B4", "A1", "B1", "C1", "A2", "A3", "A4",
                          "B3", "C2", "C4"} for _, c in calls)
    import openpyxl
    ws = openpyxl.load_workbook(io.BytesIO(outs[mode]))["Sheet1"]
    assert ws["B2"].font.bold                          # style carried over


@pytest.mark.parametrize("mode", ["1", "strict", "auto-fault"])
def test_three_way_multi_source_style_save_identical_to_mode0(mode, tmp_path, monkeypatch):
    from excelmerge.diff3_engine import SRC_LEFT, SRC_RIGHT
    from excelmerge.diff3_workers import write_merge3
    import openpyxl

    if mode == "auto-fault":
        S.need_test_build()
        monkeypatch.setenv("EXCELMERGE_NATIVE_TEST_FAULT", "cell_styles:error")
        mode = "auto"

    def book(path, rows, styler=None):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Data"
        for r in rows:
            ws.append(r)
        if styler:
            styler(ws)
        wb.save(str(path))
        return str(path)
    import shutil
    src = tmp_path / "src"
    src.mkdir()
    book(src / "l.xlsx", [H, [1, "A", "p"], [2, "b", "q"]],
         lambda ws: setattr(ws["B2"], "font", Font(bold=True)))
    book(src / "b.xlsx", [H, [1, "a", "p"], [2, "b", "q"]])
    book(src / "r.xlsx", [H, [1, "a", "p"], [2, "b", "Q"]],
         lambda ws: setattr(ws["C3"], "fill", PatternFill("solid", fgColor="00FF00")))
    outs = {}
    for m in ("0", mode):
        if m != "0":
            S.need_plumbing()
            S.need_native()
        d = tmp_path / ("m" + m)
        d.mkdir()
        l, b, r = (str(d / n) for n in ("l.xlsx", "b.xlsx", "r.xlsx"))
        for n in ("l.xlsx", "b.xlsx", "r.xlsx"):
            shutil.copyfile(str(src / n), str(d / n))
        monkeypatch.setenv("EXCELMERGE_NATIVE", m)
        out = str(d / "out.xlsx")
        write_merge3(b, out, S.three_way_inputs(l, b, r, ["Data"]), {SRC_LEFT: l, SRC_RIGHT: r})
        outs[m] = open(out, "rb").read()
    assert outs["0"] == outs[mode]
    ws = openpyxl.load_workbook(io.BytesIO(outs[mode]))["Data"]
    assert ws["B2"].font.bold and ws["C3"].fill.fgColor.rgb.endswith("00FF00")


def test_mode0_reads_the_source_once_in_python(tmp_path, monkeypatch):
    S.need_plumbing()
    called = []
    real = xw._read_source_cells_py
    monkeypatch.setattr(xw, "_read_source_cells_py",
                        lambda *a: called.append(1) or real(*a))
    a, b = _styled_pair(tmp_path)
    monkeypatch.setenv("EXCELMERGE_NATIVE", "0")
    done, err = S.run_two_way(a, b)
    assert err == [] and done and called == [1]


@pytest.mark.parametrize("cid,body,refs", CASES)
def test_native_style_replay_matches_filtered_oracle(cid, body, refs, monkeypatch):
    from excelmerge import native
    S.need_native()
    monkeypatch.setenv("EXCELMERGE_NATIVE", "1")
    xml = S.sheet(body or "")
    with _zip(xml) as book:
        scope = native.Scope("styles")
        actual = xw._SourceCells(scope).read(book, "Sheet1", refs)
        assert actual == S.v237_source_cells(book, "Sheet1", refs)
    assert S.counts(scope, "cell_styles")["attempts"] == 1


def test_native_style_validates_document_after_last_match(monkeypatch):
    from excelmerge import native
    S.need_native()
    monkeypatch.setenv("EXCELMERGE_NATIVE", "1")
    scope = native.Scope("styles")
    with _zip(S.sheet('<row r="1"><c r="A1" s="1"/></row>') + b"<") as book:
        with pytest.raises(xw.etree.XMLSyntaxError):
            xw._SourceCells(scope).read(book, "Sheet1", {"A1"})
    assert sum(S.counts(scope, "cell_styles")["refused"].values()) == 1


def test_native_style_replays_referenced_attribute_with_python_int(monkeypatch):
    from excelmerge import native
    S.need_native()
    monkeypatch.setenv("EXCELMERGE_NATIVE", "1")
    scope = native.Scope("styles")
    xml = S.sheet('<row r="1"><c r="A1" s=" +&#x31;_2 "/></row>')
    with _zip(xml) as book:
        assert xw._SourceCells(scope).read(book, "Sheet1", {"A1"})[0] == {"A1": 12}
    assert S.counts(scope, "cell_styles")["refused"] == {"N4.style_reference": 1}
