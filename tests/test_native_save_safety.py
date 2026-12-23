# -*- coding: utf-8 -*-
"""Save safety through the real save paths (design memo v4 section 7.2, step 6).

Two-way: StagedMergeWorker.run. Three-way: write_merge3. On every failure: the target and
any preexisting output are unchanged, verification ran before the replace, the staging
file (.tmp_merge / .em3_*) is gone, no .bak. N2 and N3 fault injection runs separately in
modes 1 and strict (R3-02); strict refusal and a genuine ZIP read error are distinct
branches. Each mode runs only where the fixture reaches the port (R3-06). Synthetic only.
"""
import os

import pytest

import native_s1_support as S
from excelmerge import xlsx_writer as xw

H = ["ID", "V", "W"]
COUNTER = S.r301_counterexample_sheets()
COUNTER["missing_attr_whitespace"] = COUNTER.pop("r3_missing_attr_whitespace")
COUNTER.update(S.v3_counterexample_sheets())          # V3-01 reviewer reproducers


def _pair(tmp_path, later=None):
    a = S.xlsx(tmp_path / "a.xlsx", {"Sheet1": [H, [1, "x", "p"], [2, "y", "q"]]})
    b = S.xlsx(tmp_path / "b.xlsx", {"Sheet1": [H, [1, "x", "P"], [2, "Y", "q"]]})
    if later is not None:
        S.add_member(b, "xl/worksheets/sheet9.xml", later)   # untouched by the merge
    return a, b


def _bytes(p):
    with open(p, "rb") as f:
        return f.read()


def _mode_env(monkeypatch, mode):
    if mode in ("", "1", "strict"):
        S.need_plumbing()
        if mode in ("1", "strict"):
            S.need_native()
    monkeypatch.setenv("EXCELMERGE_NATIVE", mode)


def _last_scope():
    from excelmerge import native
    rec = native.recent_scopes()
    return rec[-1] if rec else None


def _auto_without_native(mode):
    """자동 모드인데 모듈이 없는 환경(CI 등)인가. 그렇다면 네이티브 거절 대신
    '모듈 없음'으로 한 번 세고 Python 경로로 갔는지 확인한다."""
    if mode != "" or S.native_s1() is not None:
        return False
    c = _last_scope()["counters"]["order_scan"]
    assert c["unavailable"] == 1 and c["completions"] == 0, c
    assert not c["refused"] and not c["error"], c
    return True


# ── R3-01 counterexamples in a later worksheet the merge does not touch ───────

@pytest.mark.parametrize("mode", ["0", "", "1", "strict"])
@pytest.mark.parametrize("name", sorted(COUNTER))
def test_counterexample_in_untouched_later_sheet_two_way(name, mode, tmp_path, monkeypatch):
    """auto/1: NOT_SURE -> the oracle raises in verification; strict: the NOT_SURE itself
    raises NativeRequiredError. Either way the save fails before replacement."""
    _mode_env(monkeypatch, mode)
    a, b = _pair(tmp_path, COUNTER[name])
    before = _bytes(b)
    if mode != "0":
        from excelmerge import native
        native.reset_stats()
    done, err = S.run_two_way(a, b)
    assert done == [] and len(err) == 1, (done, err)
    assert _bytes(b) == before
    assert S.leftovers(tmp_path) == []
    if mode == "strict":
        c = _last_scope()["counters"]["order_scan"]
        assert sum(c["refused"].values()) == 1 and not c["bypass"], c
        assert "native" in err[0]
    elif mode in ("", "1") and not _auto_without_native(mode):
        c = _last_scope()["counters"]["order_scan"]
        assert sum(c["refused"].values()) == 1 and c["completions"] == 1, c


@pytest.mark.parametrize("name", ["r3_xml_namespace_bound", "v3_xml_id_invalid", "v3_xml_id_duplicate"])
@pytest.mark.parametrize("mode", ["0", "", "1", "strict"])
def test_counterexample_in_untouched_later_sheet_three_way(mode, name, tmp_path, monkeypatch):
    from excelmerge.diff3_engine import SRC_LEFT, SRC_RIGHT
    from excelmerge.diff3_workers import write_merge3
    _mode_env(monkeypatch, mode)
    l = S.xlsx(tmp_path / "l.xlsx", {"Data": [H, [1, "A", "p"]]})
    b = S.xlsx(tmp_path / "b.xlsx", {"Data": [H, [1, "a", "p"]]})
    r = S.xlsx(tmp_path / "r.xlsx", {"Data": [H, [1, "a", "P"]]})
    S.add_member(b, "xl/worksheets/sheet9.xml", COUNTER[name])
    out = str(tmp_path / "out.xlsx")
    with open(out, "wb") as f:
        f.write(b"preexisting output")
    if mode != "0":
        from excelmerge import native
        native.reset_stats()
    with pytest.raises(Exception):
        write_merge3(b, out, S.three_way_inputs(l, b, r, ["Data"]),
                     {SRC_LEFT: l, SRC_RIGHT: r})
    assert _bytes(out) == b"preexisting output"
    assert S.leftovers(tmp_path) == []
    if mode in ("", "1", "strict") and not _auto_without_native(mode):
        c = _last_scope()["counters"]["order_scan"]
        assert sum(c["refused"].values()) == 1, c


def _replace_member(path, name, data):
    import zipfile
    with zipfile.ZipFile(path) as z:
        members = [(i, data if i.filename == name else z.read(i.filename)) for i in z.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for info, d in members:
            z.writestr(info, d)


@pytest.mark.parametrize("name", ["v3_xml_id_invalid", "v3_xml_id_duplicate"])
@pytest.mark.parametrize("mode", ["0", "", "1", "strict"])
def test_v3_registered_second_sheet_two_way(name, mode, tmp_path, monkeypatch):
    """V3-01 reviewer case: the broken sheet is a real, workbook-registered second sheet."""
    _mode_env(monkeypatch, mode)
    a = S.xlsx(tmp_path / "a.xlsx", {"Sheet1": [H, [1, "x", "p"], [2, "y", "q"]], "Sheet2": [H]})
    b = S.xlsx(tmp_path / "b.xlsx", {"Sheet1": [H, [1, "x", "P"], [2, "Y", "q"]], "Sheet2": [H]})
    _replace_member(b, "xl/worksheets/sheet2.xml", COUNTER[name])
    before = _bytes(b)
    if mode != "0":
        from excelmerge import native
        native.reset_stats()
    done, err = S.run_two_way(a, b, sheet="Sheet1")
    assert done == [] and len(err) == 1, (done, err)
    assert _bytes(b) == before
    assert S.leftovers(tmp_path) == []
    if mode == "strict":
        c = _last_scope()["counters"]["order_scan"]
        assert sum(c["refused"].values()) == 1 and not c["bypass"], c
    elif mode in ("", "1") and not _auto_without_native(mode):
        c = _last_scope()["counters"]["order_scan"]
        assert sum(c["refused"].values()) == 1 and c["completions"] == 1, c


@pytest.mark.parametrize("name", ["v3_xml_id_invalid", "v3_xml_id_duplicate"])
@pytest.mark.parametrize("mode", ["0", "", "1", "strict"])
def test_v3_registered_second_sheet_three_way(name, mode, tmp_path, monkeypatch):
    """V3-01 reviewer case on the three-way path: the template's registered second sheet is
    broken; the merge of the first sheet must not replace the existing output."""
    from excelmerge.diff3_engine import SRC_LEFT, SRC_RIGHT
    from excelmerge.diff3_workers import write_merge3
    _mode_env(monkeypatch, mode)
    l = S.xlsx(tmp_path / "l.xlsx", {"Data": [H, [1, "A", "p"]], "Other": [H]})
    b = S.xlsx(tmp_path / "b.xlsx", {"Data": [H, [1, "a", "p"]], "Other": [H]})
    r = S.xlsx(tmp_path / "r.xlsx", {"Data": [H, [1, "a", "P"]], "Other": [H]})
    inputs = S.three_way_inputs(l, b, r, ["Data"])
    _replace_member(b, "xl/worksheets/sheet2.xml", COUNTER[name])
    out = str(tmp_path / "out.xlsx")
    with open(out, "wb") as f:
        f.write(b"preexisting output")
    with pytest.raises(Exception):
        write_merge3(b, out, inputs, {SRC_LEFT: l, SRC_RIGHT: r})
    assert _bytes(out) == b"preexisting output"
    assert S.leftovers(tmp_path) == []


# ── fault injection (test-hooks build) ─────────────────────────────────────────

@pytest.mark.parametrize("mode", ["1", "strict"])
@pytest.mark.parametrize("fault", ["order_scan:error", "formula_scan:error", "promote:error",
                                 "order_scan:panic", "formula_scan:panic", "promote:panic",
                                 "cell_styles:error", "cell_styles:panic"])
def test_injected_native_failure_fails_two_way_save(fault, mode, tmp_path, monkeypatch):
    S.need_test_build()
    _mode_env(monkeypatch, mode)
    monkeypatch.setenv("EXCELMERGE_NATIVE_TEST_FAULT", fault)
    a, b = _pair(tmp_path)
    before = _bytes(b)
    done, err = S.run_two_way(a, b)
    assert done == [] and len(err) == 1 and "native" in err[0], err
    assert _bytes(b) == before
    assert S.leftovers(tmp_path) == []
    op = fault.split(":")[0]
    c = _last_scope()["counters"][op]
    assert sum(c["error"].values()) == 1 and c["attempts"] == 1, c


@pytest.mark.parametrize("fault", ["order_scan:error", "formula_scan:error", "promote:panic",
                                   "cell_styles:error"])
def test_injected_native_failure_in_auto_gives_python_result(fault, tmp_path, monkeypatch):
    S.need_test_build()
    _mode_env(monkeypatch, "")
    monkeypatch.setenv("EXCELMERGE_NATIVE_TEST_FAULT", fault)
    a, b = _pair(tmp_path)
    done, err = S.run_two_way(a, b)
    assert err == [] and done, err
    from excelmerge.loaders import clear_values_cache, load_values_any
    clear_values_cache()
    assert load_values_any(b)[1][2] == "p" and load_values_any(b)[2][1] == "y"
    op = fault.split(":")[0]
    c = _last_scope()["counters"][op]
    assert sum(c["error"].values()) == 1 and c["completions"] == 0, c


@pytest.mark.parametrize("op", ["order_scan", "formula_scan"])
def test_strict_refusal_is_not_a_zip_error(op, tmp_path, monkeypatch):
    """(i) strict + injected refuse -> NativeRequiredError, one refused, no bypass;
    (ii) a CRC-broken member in a standalone scan -> bypass io, the ZIP error."""
    S.need_test_build()
    from excelmerge import native
    _mode_env(monkeypatch, "strict")
    monkeypatch.setenv("EXCELMERGE_NATIVE_TEST_FAULT", op + ":refuse")
    a, b = _pair(tmp_path)
    before = _bytes(b)
    done, err = S.run_two_way(a, b)
    assert done == [] and len(err) == 1
    assert _bytes(b) == before and S.leftovers(tmp_path) == []
    c = _last_scope()["counters"][op]
    assert c["refused"] == {"TEST.refuse": 1} and not c["bypass"], c
    monkeypatch.delenv("EXCELMERGE_NATIVE_TEST_FAULT")
    import io
    import zipfile
    raw = bytearray(S.zip_bytes({"xl/worksheets/sheet1.xml": S.sheet('<row r="1"/>')}))
    raw[raw.find(b"<row") + 1] = ord("R")
    scope = native.Scope("crc")
    fn = xw._sheet_order_mismatches if op == "order_scan" else xw._formula_mismatches
    with pytest.raises(zipfile.BadZipFile):
        fn(io.BytesIO(bytes(raw)), native_scope=scope)
    c = S.counts(scope, op)
    assert c["attempts"] == 0 and c["bypass"] == {"io": 1}


@pytest.mark.parametrize("mode", ["1", "strict"])
@pytest.mark.parametrize("fault", ["order_scan:error", "formula_scan:error", "cell_styles:error"])
def test_injected_native_failure_fails_three_way_save(fault, mode, tmp_path, monkeypatch):
    S.need_test_build()
    from excelmerge.diff3_engine import SRC_LEFT, SRC_RIGHT
    from excelmerge.diff3_workers import write_merge3
    _mode_env(monkeypatch, mode)
    monkeypatch.setenv("EXCELMERGE_NATIVE_TEST_FAULT", fault)
    l = S.xlsx(tmp_path / "l.xlsx", {"Data": [H, [1, "A", "p"]], "More": [H, [1, "M", "n"]]})
    b = S.xlsx(tmp_path / "b.xlsx", {"Data": [H, [1, "a", "p"]], "More": [H, [1, "m", "n"]]})
    r = S.xlsx(tmp_path / "r.xlsx", {"Data": [H, [1, "a", "P"]], "More": [H, [1, "m", "N"]]})
    out = str(tmp_path / "out.xlsx")
    from excelmerge import native
    with pytest.raises(native.NativeRequiredError):
        write_merge3(b, out, S.three_way_inputs(l, b, r, ["Data", "More"]),
                     {SRC_LEFT: l, SRC_RIGHT: r})
    assert not os.path.exists(out)
    assert S.leftovers(tmp_path) == []


# ── supported saves in strict, replace failure ─────────────────────────────────

def test_strict_two_way_success_exact_counts(tmp_path, monkeypatch):
    _mode_env(monkeypatch, "strict")
    from excelmerge import native
    native.reset_stats()
    a, b = _pair(tmp_path)
    done, err = S.run_two_way(a, b)
    assert err == [] and done
    rec = native.recent_scopes()
    assert len(rec) == 1
    for op, n in (("promote", 1), ("order_scan", 1), ("formula_scan", 1)):
        c = rec[0]["counters"][op]
        assert c["attempts"] == c["completions"] == n, (op, c)
        assert not c["refused"] and not c["error"] and not c["bypass"], (op, c)
    assert S.leftovers(tmp_path) == []


@pytest.mark.parametrize("mode", ["0", "strict"])
def test_replace_failure_leaves_target_unchanged(mode, tmp_path, monkeypatch):
    _mode_env(monkeypatch, mode)
    a, b = _pair(tmp_path)
    before = _bytes(b)

    def boom(src, dst, **kw):
        raise OSError("replace refused (test)")
    monkeypatch.setattr(xw, "replace_file", boom)
    done, err = S.run_two_way(a, b)
    assert done == [] and len(err) == 1 and "replace refused" in err[0]
    assert _bytes(b) == before
    assert S.leftovers(tmp_path) == []



# ── V4-01: V3-02 fixtures (oracle-accepted) through both real save paths ──────

ACCEPTED = S.v3_oracle_accepted_sheets()


@pytest.mark.parametrize("where", ["later_member", "registered_sheet"])
@pytest.mark.parametrize("name", sorted(ACCEPTED))
@pytest.mark.parametrize("mode", ["0", "", "1", "strict"])
def test_v3_02_untouched_sheet_two_way(mode, name, where, tmp_path, monkeypatch):
    """The oracle accepts these sheets: off/auto/1 save (auto and 1 through the oracle
    replay after one refusal); strict refuses, keeps the target and removes the stage."""
    _mode_env(monkeypatch, mode)
    if where == "later_member":
        a, b = _pair(tmp_path, ACCEPTED[name])
    else:
        a = S.xlsx(tmp_path / "a.xlsx", {"Sheet1": [H, [1, "x", "p"], [2, "y", "q"]], "Sheet2": [H]})
        b = S.xlsx(tmp_path / "b.xlsx", {"Sheet1": [H, [1, "x", "P"], [2, "Y", "q"]], "Sheet2": [H]})
        _replace_member(b, "xl/worksheets/sheet2.xml", ACCEPTED[name])
    before = _bytes(b)
    if mode != "0":
        from excelmerge import native
        native.reset_stats()
    done, err = S.run_two_way(a, b, sheet="Sheet1")
    assert S.leftovers(tmp_path) == []
    if mode == "strict":
        assert done == [] and len(err) == 1 and "native" in err[0], (done, err)
        assert _bytes(b) == before
        c = _last_scope()["counters"]["order_scan"]
        assert sum(c["refused"].values()) == 1 and not c["bypass"], c
    else:
        assert err == [] and done, err
        assert _bytes(b) != before
        if mode in ("", "1") and not _auto_without_native(mode):
            c = _last_scope()["counters"]["order_scan"]
            assert sum(c["refused"].values()) == 1 and c["completions"] == 1 and not c["error"], c


@pytest.mark.parametrize("where", ["later_member", "registered_sheet"])
@pytest.mark.parametrize("name", sorted(ACCEPTED))
@pytest.mark.parametrize("mode", ["0", "", "1", "strict"])
def test_v3_02_untouched_sheet_three_way(mode, name, where, tmp_path, monkeypatch):
    from excelmerge.diff3_engine import SRC_LEFT, SRC_RIGHT
    from excelmerge.diff3_workers import write_merge3
    _mode_env(monkeypatch, mode)
    l = S.xlsx(tmp_path / "l.xlsx", {"Data": [H, [1, "A", "p"]], "Other": [H]})
    b = S.xlsx(tmp_path / "b.xlsx", {"Data": [H, [1, "a", "p"]], "Other": [H]})
    r = S.xlsx(tmp_path / "r.xlsx", {"Data": [H, [1, "a", "P"]], "Other": [H]})
    inputs = S.three_way_inputs(l, b, r, ["Data"])
    if where == "later_member":
        S.add_member(b, "xl/worksheets/sheet9.xml", ACCEPTED[name])
    else:
        _replace_member(b, "xl/worksheets/sheet2.xml", ACCEPTED[name])
    out = str(tmp_path / "out.xlsx")
    with open(out, "wb") as f:
        f.write(b"preexisting output")
    if mode != "0":
        from excelmerge import native
        native.reset_stats()
    if mode == "strict":
        from excelmerge import native
        with pytest.raises(native.NativeRequiredError):
            write_merge3(b, out, inputs, {SRC_LEFT: l, SRC_RIGHT: r})
        assert _bytes(out) == b"preexisting output"
    else:
        write_merge3(b, out, inputs, {SRC_LEFT: l, SRC_RIGHT: r})
        assert _bytes(out) != b"preexisting output"
        if mode in ("", "1") and not _auto_without_native(mode):
            # members are scanned in sorted order: sheet1, sheet2, then sheet9 (later member)
            first_refused = 2 if where == "later_member" else 1
            c = _last_scope()["counters"]["order_scan"]
            assert sum(c["refused"].values()) == 1 and c["completions"] == first_refused, c
            assert not c["error"], c
    assert S.leftovers(tmp_path) == []
