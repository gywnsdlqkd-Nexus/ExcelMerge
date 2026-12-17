# -*- coding: utf-8 -*-
"""Frozen-gate data (design memo v4 7.5, step 10): the selfcheck JSON carries, per verified
save, the native counts attributable to that save, with expected counts from the fixture.
Runs the real selfcheck entry in a fresh interpreter on a synthetic multi-sheet pair."""
import json
import os
import subprocess
import sys

import openpyxl
import pytest
from openpyxl.styles import Font

import native_s1_support as S

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
H = ["ID", "Desc", "Num"]
_RUN = r'''
import sys
sys.path.insert(0, sys.argv[1])
from excelmerge import selfcheck
selfcheck.isolate_environment()
sys.exit(selfcheck.main(["ExcelMerge", "--selfcheck"] + sys.argv[2:5]))
'''


def _book(path, data, bold=None):
    wb = openpyxl.Workbook()
    first = True
    for name, rows in data.items():
        ws = wb.active if first else wb.create_sheet(name)
        ws.title = name
        first = False
        for r in rows:
            ws.append(r)
    if bold:
        wb[bold[0]][bold[1]].font = Font(bold=True)
    wb.save(str(path))
    return str(path)


def _pair(d):
    a = _book(d / "a.xlsx", {"Data": [H, ["k1", "old", 10], ["k2", "same", 20]],
                             "More": [H, ["m1", "alpha", 1], ["m2", "beta", 2]]}, bold=("Data", "B2"))
    b = _book(d / "b.xlsx", {"Data": [H, ["k1", "new", 11], ["k2", "same", 20], ["k3", "row", 30]],
                             "More": [H, ["m1", "ALPHA", 1], ["m2", "beta", 3]]})
    return a, b


def _run(tmp_path, mode, pair=None):
    a, b = pair or _pair(tmp_path)
    out = str(tmp_path / "r.json")
    env = dict(os.environ, QT_QPA_PLATFORM="offscreen")
    if mode is None:
        env.pop("EXCELMERGE_NATIVE", None)
    else:
        env["EXCELMERGE_NATIVE"] = mode
    r = subprocess.run([sys.executable, "-B", "-X", "utf8", "-I", "-c", _RUN, ROOT, a, b, out],
                       capture_output=True, text=True, env=env, timeout=300)
    return r.returncode, json.load(open(out, encoding="utf-8"))


EXPECTED = {"2파일 저장": {"promote": 1, "order_scan": 2, "formula_scan": 2, "cell_styles": 1},
            "3파일 저장": {"promote": 2, "order_scan": 4, "formula_scan": 4, "cell_styles": 2}}


@pytest.mark.parametrize("mode", ["1", "strict"])
def test_selfcheck_native_counts_exact(mode, tmp_path):
    S.need_native()
    rc, res = _run(tmp_path, mode)
    assert rc == 0 and res["ok"], [c for c in res["checks"] if not c["ok"]]
    saves = {s["save"]: s for s in res["native_saves"]}
    assert set(saves) == set(EXPECTED)
    for name, want in EXPECTED.items():
        s = saves[name]
        assert s["expected"] == want and len(s["scopes"]) == 1
        for op, n in want.items():
            c = s["scopes"][0]["counters"][op]
            assert c["attempts"] == c["completions"] == n, (name, op, c)
            assert not c["refused"] and not c["error"] and not c["bypass"], (name, op, c)
    reads = {r["check"]: r for r in res["native_reads"]}
    assert set(reads) == {"content_equal 같은 값 쌍", "content_equal 다른 값 쌍", "SheetDiffWorker",
                          "load_values_any"}
    for r in reads.values():
        assert r["label"].startswith("read:") and set(r["counters"]) == set(r["expected"])
        for op, n in r["expected"].items():
            c = r["counters"][op]
            assert c["attempts"] == c["completions"] == n > 0, (r["check"], op, c)
            assert not c["refused"] and not c["error"] and not c["bypass"], (r["check"], op, c)
    names = [c["name"] for c in res["checks"]]
    assert "읽기 네이티브 집계 = 기대 횟수(load_values_any)" in names
    assert "네이티브 집계 = 기대 횟수(2파일 저장)" in names
    assert "네이티브 집계 = 기대 횟수(3파일 저장)" in names


@pytest.mark.parametrize("mode", ["1", "strict"])
def test_selfcheck_mixed_style_sources(mode, tmp_path):
    """삭제만, 삭제와 수정, 삽입만 있는 시트를 함께 저장한다."""
    S.need_native()
    old = [H, ["m1", "same", 1], ["m2", "remove", 2]]
    a = _book(tmp_path / "a.xlsx", {
        "Data": [H, ["k1", "old", 1]], "Delete": old, "Mixed": old, "Insert": old[:2]})
    b = _book(tmp_path / "b.xlsx", {
        "Data": [H, ["k1", "new", 1]], "Delete": old[:2],
        "Mixed": [H, ["m1", "changed", 1]], "Insert": old})
    rc, res = _run(tmp_path, mode, (a, b))
    assert rc == 0 and res["ok"], [c for c in res["checks"] if not c["ok"]]
    save = next(s for s in res["native_saves"] if s["save"] == "3파일 저장")
    assert save["expected"] == dict(promote=4, order_scan=16, formula_scan=16, cell_styles=3)
    styles = save["scopes"][0]["counters"]["cell_styles"]
    assert styles["attempts"] == styles["completions"] == 3


def test_expected_style_reads_after_promotion(tmp_path):
    from excelmerge.selfcheck import _expected_style_reads
    path = _book(tmp_path / "base.xlsx", {"Data": [H, ["alone"], ["keep", "old"]]})
    # A2가 비면 행이 사라져 왼쪽 원본 서식은 불필요하다. B3은 같은 행에 키가 남는다.
    patches = {"A2": "", "B3": ""}
    refs = {"A2": ("left", "A2"), "B3": ("right", "B3")}
    assert _expected_style_reads(path, "Data", patches, {}, refs) == 1
    inserts = {3: [(0, "x", ("left", "A4")), (1, "y", ("left", "B4"))]}
    assert _expected_style_reads(path, "Data", patches, inserts, refs) == 2
    assert _expected_style_reads(path, "Data", {"A2": ""}, {}, {"A2": "A2"}) == 0


@pytest.mark.parametrize("mode", ["required", "strict"])
def test_no_style_source_rejects_unexpected_call(monkeypatch, mode):
    from excelmerge import selfcheck
    counters = {"promote": dict(attempts=1, completions=1)}
    monkeypatch.setattr(selfcheck, "_NATIVE_SAVES", [
        dict(save="삭제", mode=mode, expected=dict(promote=1, cell_styles=0),
             scopes=[dict(counters=counters)])])
    got = []
    selfcheck._native_save_checks(lambda n, ok, detail: got.append(ok))
    counters["cell_styles"] = dict(attempts=1, completions=1)
    selfcheck._native_save_checks(lambda n, ok, detail: got.append(ok))
    assert got == [True, False]


def test_selfcheck_mode0_rollback_has_no_native_calls(tmp_path):
    rc, res = _run(tmp_path, "0")
    assert rc == 0 and res["ok"], [c for c in res["checks"] if not c["ok"]]
    assert len(res["native_saves"]) == 2
    for s in res["native_saves"]:
        assert s["mode"] == "off" and len(s["scopes"]) == 1
        assert all(c["attempts"] == 0 and c["bypass"].get("off") for c in s["scopes"][0]["counters"].values())
    assert len(res["native_reads"]) == 4
    for r in res["native_reads"]:
        assert r["mode"] == "off" and sum(c["attempts"] for c in r["counters"].values()) == 0


@pytest.mark.parametrize("mode", ["required", "strict", "auto"])
@pytest.mark.parametrize("name", EXPECTED)
@pytest.mark.parametrize("fault", ["missing", "low"])
def test_style_count_gate(monkeypatch, mode, name, fault):
    from excelmerge import selfcheck
    expected = EXPECTED[name]
    counters = {op: dict(attempts=n, completions=n) for op, n in expected.items()}
    if fault == "missing":
        del counters["cell_styles"]
    else:
        low = expected["cell_styles"] - 1
        counters["cell_styles"] = dict(attempts=low, completions=low)
    monkeypatch.setattr(selfcheck, "_NATIVE_SAVES", [
        dict(save=name, mode=mode, expected=expected, scopes=[dict(counters=counters)])])
    got = []
    selfcheck._native_save_checks(lambda n, ok, detail: got.append((ok, detail)))
    if mode == "auto":
        assert not got
    else:
        assert len(got) == 1 and not got[0][0] and "cell_styles" in got[0][1]


def test_native_save_checks_negative_control():
    """A count below the expectation, a refusal, or a missing scope fails the check."""
    from excelmerge import selfcheck
    good = {"attempts": 2, "completions": 2, "refused": {}, "unavailable": 0, "stale": 0,
            "incompatible": 0, "error": {}, "bypass": {}}
    cases = [
        ({"order_scan": dict(good, completions=1, refused={"W0.cr": 1})}, False),
        ({"order_scan": dict(good, attempts=1, completions=1)}, False),
        ({"order_scan": good}, True),
    ]
    for counters, want in cases:
        selfcheck._NATIVE_SAVES[:] = [{"save": "x", "mode": "strict", "expected": {"order_scan": 2},
                                       "scopes": [{"scope_id": 1, "label": "t", "mode": "strict",
                                                   "counters": counters}]}]
        got = []
        selfcheck._native_save_checks(lambda n, c, d="": got.append(bool(c)))
        assert got == [want], (counters, got)
    selfcheck._NATIVE_SAVES[:] = [{"save": "x", "mode": "1", "expected": {"order_scan": 2}, "scopes": []}]
    selfcheck._NATIVE_SAVES[0]["mode"] = "required"
    got = []
    selfcheck._native_save_checks(lambda n, c, d="": got.append(bool(c)))
    assert got == [False]
    selfcheck._NATIVE_SAVES.clear()
