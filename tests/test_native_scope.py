# -*- coding: utf-8 -*-
"""Scope per logical save (design memo v4 sections 2.1-2.2, step 2; review R2-05).

Two-way: one scope per direction, created before promotion and passed explicitly to
promotion, style lookup and verification. Three-way: one outer scope for the whole save.
The mode is read once when the scope is created. Every dispatch adds one attempt and
exactly one terminal outcome; deliberate skips are counted as bypass. Synthetic data only.
"""
import pytest

import native_s1_support as S
from excelmerge import xlsx_writer as xw

H = ["ID", "V", "W"]


def _capture(monkeypatch, module, names):
    """Wraps module-level functions to record the native_scope each call receives."""
    seen = []
    for n in names:
        real = getattr(module, n)

        def wrapper(*a, _real=real, _n=n, **k):
            seen.append((_n, k.get("native_scope")))
            return _real(*a, **k)
        monkeypatch.setattr(module, n, wrapper)
    return seen


def test_scope_counts_one_terminal_outcome_per_dispatch(monkeypatch):
    native = S.need_scope()
    monkeypatch.setenv("EXCELMERGE_NATIVE", "")
    sc = native.Scope("t")
    sc.bypass("order_scan", "io")
    c = sc.counters()["order_scan"]
    assert c["attempts"] == 0 and c["bypass"] == {"io": 1}
    # every terminal outcome is counted once per attempt (whatever the module state)
    sc.dispatch("order_scan", lambda mod, x: x, None, refusal=lambda r: r)
    c = sc.counters()["order_scan"]
    assert c["attempts"] == 1 and native.terminal_count(c) == 1


def test_scope_mode_is_read_once(monkeypatch):
    native = S.need_scope()
    monkeypatch.setenv("EXCELMERGE_NATIVE", "0")
    sc = native.Scope("t")
    monkeypatch.setenv("EXCELMERGE_NATIVE", "strict")
    assert sc.mode == "off" and not sc.native_enabled()
    assert native.Scope("u").mode == "strict"


def test_mode0_wrappers_only_bypass(tmp_path, monkeypatch):
    """Mode 0: no attempt anywhere, the save result is today's."""
    native = S.need_plumbing()
    a = S.xlsx(tmp_path / "a.xlsx", {"Sheet1": [H, [1, "x", "p"], [2, "y", "q"]]})
    b = S.xlsx(tmp_path / "b.xlsx", {"Sheet1": [H, [1, "x", "P"], [2, "Y", "q"]]})
    monkeypatch.setenv("EXCELMERGE_NATIVE", "0")
    native.reset_stats()
    done, err = S.run_two_way(a, b)
    assert err == [] and done
    scopes = native.recent_scopes()
    assert scopes, "the worker must finish (register) its scope"
    for s in scopes:
        for op, c in s["counters"].items():
            assert c["attempts"] == 0, (op, c)


def test_two_way_direction_keeps_one_scope_after_env_change(tmp_path, monkeypatch):
    """R2-05: EXCELMERGE_NATIVE changes after promotion; the later scans of the same
    direction see the same scope (same mode and ID)."""
    native = S.need_plumbing()
    from excelmerge import workers
    a = S.xlsx(tmp_path / "a.xlsx", {"Sheet1": [H, [1, "x", "p"], [2, "y", "q"]]})
    b = S.xlsx(tmp_path / "b.xlsx", {"Sheet1": [H, [1, "x", "P"], [2, "Y", "q"]]})
    monkeypatch.setenv("EXCELMERGE_NATIVE", "0")
    real_promote = workers._promote_empty_cols_to_delete
    seen = []

    def promote(*a_, **k):
        seen.append(("promote", k.get("native_scope")))
        out = real_promote(*a_, **k)
        monkeypatch.setenv("EXCELMERGE_NATIVE", "strict")   # after promotion
        return out
    monkeypatch.setattr(workers, "_promote_empty_cols_to_delete", promote)
    writes = _capture(monkeypatch, workers, ["_write_patches_to_file"])
    native.reset_stats()
    done, err = S.run_two_way(a, b)
    assert err == [] and done
    scopes = [s for n, s in seen + writes]
    assert len(scopes) == 2 and scopes[0] is not None and scopes[0] is scopes[1]
    assert scopes[0].mode == "off"
    rec = native.recent_scopes()
    assert [r["scope_id"] for r in rec] == [scopes[0].scope_id]
    assert rec[0]["counters"]["order_scan"]["bypass"] == {"off": 1}


def test_three_way_one_scope_for_all_sheets(tmp_path, monkeypatch):
    """One outer scope across sheets; counters summed over every inner write."""
    native = S.need_plumbing()
    from excelmerge import diff3_workers
    from excelmerge.diff3_engine import SRC_LEFT, SRC_RIGHT
    base = {"Data": [H, [1, "a", "p"], [2, "b", "q"]], "More": [H, [1, "m", "n"]]}
    left = {"Data": [H, [1, "A", "p"], [2, "b", "q"]], "More": [H, [1, "M", "n"]]}
    right = {"Data": [H, [1, "a", "p"], [2, "b", "Q"]], "More": [H, [1, "m", "N"]]}
    l = S.xlsx(tmp_path / "l.xlsx", left)
    b = S.xlsx(tmp_path / "b.xlsx", base)
    r = S.xlsx(tmp_path / "r.xlsx", right)
    sheets = S.three_way_inputs(l, b, r, ["Data", "More"])
    seen = _capture(monkeypatch, diff3_workers,
                    ["_promote_empty_cols_to_delete", "_write_patches_to_file"])
    mode = "strict" if S.native_s1() is not None else "0"
    monkeypatch.setenv("EXCELMERGE_NATIVE", mode)
    native.reset_stats()
    diff3_workers.write_merge3(b, str(tmp_path / "out.xlsx"), sheets,
                               {SRC_LEFT: l, SRC_RIGHT: r})
    scopes = {id(s) for _n, s in seen}
    assert len(seen) == 4 and len(scopes) == 1 and seen[0][1] is not None
    rec = native.recent_scopes()
    assert len(rec) == 1 and rec[0]["scope_id"] == seen[0][1].scope_id
    if mode == "strict":
        c = rec[0]["counters"]
        S.assert_exact(seen[0][1], "promote", 2)
        S.assert_exact(seen[0][1], "order_scan", 4)     # 2 inner writes x 2 worksheets
        S.assert_exact(seen[0][1], "formula_scan", 4)
        assert c["promote"]["completions"] == 2


def test_standalone_call_makes_its_own_scope(monkeypatch):
    S.need_ports()
    monkeypatch.setenv("EXCELMERGE_NATIVE", "0")
    z = S.scan_zip([S.sheet('<row r="1"/>')])
    assert xw._sheet_order_mismatches(z) == []
    assert xw._formula_mismatches(S.scan_zip([S.sheet('<row r="1"/>')])) == []
