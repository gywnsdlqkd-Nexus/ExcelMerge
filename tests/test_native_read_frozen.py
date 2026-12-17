# -*- coding: utf-8 -*-
"""Frozen gate of the read ports, step R12 (read design memo v2, 12.6; 8.2).

- The selfcheck read section: pinned outputs through the public paths (content_equal,
  a real SheetDiffWorker run, one cold load_values_any) and exact native counts per op
  (modes 1 and strict), zero native attempts in mode 0, record only in auto.
- Its known-answer negative controls: a refusal, a bypass, a short count, an unexpected op
  or a wrong pinned output must fail.
- The selfcheck save gate selects save scopes by scope id, not by slicing the 64-entry
  recent_scopes() ring, and ignores read: scopes.
- The release guard of ExcelMerge.spec: the collected python-calamine binding must be in
  the read pairing table.
Synthetic data only.
"""
import importlib.util
import os
import sys

import pytest

from native_read_support import need_read

from excelmerge import native, selfcheck

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def _bn():
    spec = importlib.util.spec_from_file_location("_bn_r12", os.path.join(ROOT, "native", "build_native.py"))
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    return m


@pytest.fixture
def qapp():
    from PyQt5.QtWidgets import QApplication
    return QApplication.instance() or QApplication(["test"])


def _run_read_checks(tmp_path):
    got = []
    selfcheck._read_checks(lambda n, c, d="": got.append((n, bool(c), d)), str(tmp_path))
    return got


EXPECTED = {"content_equal 같은 값 쌍": {"read_open": 1, "sheet_equal": 2},
            "content_equal 다른 값 쌍": {"read_open": 1, "sheet_equal": 2},
            "SheetDiffWorker": {"read_open": 1, "sheet_equal": 2},
            "load_values_any": {"load_values": 1}}


@pytest.mark.parametrize("mode", ["0", "", "1", "strict"])
def test_selfcheck_read_section(tmp_path, monkeypatch, qapp, mode):
    if mode in ("1", "strict"):
        need_read()        # 모드를 바꾸기 전에 — 모듈이 없는 환경(CI)에서는 건너뛴다
    monkeypatch.setenv("EXCELMERGE_NATIVE", mode)
    monkeypatch.delenv("EXCELMERGE_NATIVE_OPS_OFF", raising=False)
    monkeypatch.delenv("EXCELMERGE_NATIVE_TEST_FAULT", raising=False)
    got = _run_read_checks(tmp_path)
    assert got and all(c for _, c, _ in got), [g for g in got if not g[1]]
    names = [n for n, _, _ in got]
    for pinned in ("읽기: content_equal 같은 값 쌍 = True", "읽기: content_equal 다른 값 쌍 = False",
                   "읽기: 시트 탭 판정 = ['More']", "읽기: 값 읽기(캐시 없음) = 고정값"):
        assert pinned in names
    recs = {r["check"]: r for r in selfcheck._NATIVE_READS}
    assert set(recs) == set(EXPECTED)
    for check, want in EXPECTED.items():
        r = recs[check]
        assert r["label"].startswith("read:")
        cs = r["counters"]
        if mode == "0":
            assert r["mode"] == "off"
            assert sum(c["attempts"] for c in cs.values()) == 0
        elif mode in ("1", "strict"):
            assert set(cs) == set(want), (check, cs)
            for op, n in want.items():
                c = cs[op]
                assert c["attempts"] == c["completions"] == n, (check, op, c)
                assert not c["refused"] and not c["error"] and not c["bypass"], (check, op, c)
    if mode in ("1", "strict"):
        assert sum(1 for n in names if n.startswith("읽기 네이티브 집계 = 기대 횟수")) == 4
    if mode == "0":
        assert sum(1 for n in names if n.startswith("읽기 네이티브 꺼짐")) == 4
    if mode == "":
        assert not any(n.startswith("읽기 네이티브") for n in names)


def test_read_section_wrong_pinned_output_fails(tmp_path, monkeypatch, qapp):
    monkeypatch.setenv("EXCELMERGE_NATIVE", "0")
    monkeypatch.setattr(selfcheck, "_READ_LOAD_EXPECTED", [["ID"]])
    got = dict((n, c) for n, c, _ in _run_read_checks(tmp_path))
    assert got["읽기: 값 읽기(캐시 없음) = 고정값"] is False


def test_read_section_refusal_fails_in_strict_and_required(tmp_path, monkeypatch, qapp):
    """Known-answer negative gate: with the port switched off the counts no longer equal the
    expectation, so the check must fail (it must not pass on the Python path alone)."""
    need_read()
    for mode in ("1", "strict"):
        monkeypatch.setenv("EXCELMERGE_NATIVE", mode)
        monkeypatch.setenv("EXCELMERGE_NATIVE_OPS_OFF", "load_values")
        got = dict((n, c) for n, c, _ in _run_read_checks(tmp_path / mode))
        assert got["읽기: 값 읽기(캐시 없음) = 고정값"] is True          # Python answered
        assert got["읽기 네이티브 집계 = 기대 횟수(load_values_any)"] is False
        assert got["읽기 네이티브 집계 = 기대 횟수(SheetDiffWorker)"] is True


def test_native_read_checks_negative_controls():
    good = {"attempts": 1, "completions": 1, "refused": {}, "unavailable": 0, "stale": 0,
            "incompatible": 0, "error": {}, "bypass": {}}
    cases = [
        ("strict", {"load_values": good}, True),
        ("strict", {"load_values": dict(good, completions=0, refused={"F.nonfinite": 1})}, False),
        ("required", {"load_values": dict(good, attempts=0, completions=0, bypass={"cached": 1})}, False),
        ("required", {"load_values": good, "read_open": dict(good)}, False),          # unexpected op
        ("required", {"load_values": dict(good, attempts=2, completions=2)}, False),   # count != expected
        ("off", {"load_values": dict(good, completions=0)}, False),                     # attempts in mode 0
        ("off", {"load_values": dict(good, attempts=0, completions=0, bypass={"off": 1})}, True),
    ]
    try:
        for mode, counters, want in cases:
            selfcheck._NATIVE_READS[:] = [{"check": "x", "scope_id": 1, "label": "read:selfcheck-load",
                                           "mode": mode, "expected": {"load_values": 1}, "counters": counters}]
            got = []
            selfcheck._native_read_checks(lambda n, c, d="": got.append(bool(c)))
            assert got == [want], (mode, counters, got)
    finally:
        selfcheck._NATIVE_READS.clear()


def test_save_gate_selects_by_scope_id_past_the_ring():
    """_note_native_save keeps exactly the save scopes created after the marker, even when
    more than 64 read scopes finished in between (recent_scopes() is a 64-entry ring, so an
    index taken before the save would point at the wrong entry), and ignores read: scopes."""
    selfcheck._NATIVE_SAVES.clear()
    try:
        old = native.Scope("two-way old", mode_value="off")
        old.finish()
        n0 = selfcheck._scopes_now()
        len_before = len(native.recent_scopes())
        for _ in range(70):
            native.Scope("read:sheet-diff", mode_value="off").finish()
        save = native.Scope("two-way a2b", mode_value="off")
        save.bypass("promote", "off")
        save.finish()
        native.Scope("read:load", mode_value="off").finish()
        assert len(native.recent_scopes()) == 64
        if len_before == 64:      # ring already full: the old slice [len_before:] is empty
            assert native.recent_scopes()[len_before:] == []
        selfcheck._note_native_save("x", n0, {"promote": 1})
        rec = selfcheck._NATIVE_SAVES[-1]
        assert [s["scope_id"] for s in rec["scopes"]] == [save.scope_id]
    finally:
        selfcheck._NATIVE_SAVES.clear()


# ── release guard: python-calamine binding in the pairing table ──────────────

def test_read_pairing_table_matches_the_shim():
    assert _bn().read_pairing_table(ROOT) == native.READ_PAIRING


def test_binding_guard(tmp_path):
    bn = _bn()
    import python_calamine._python_calamine as b
    real = b.__file__
    name = os.path.basename(real)
    table = bn.read_pairing_table(ROOT)
    if sys.version_info[:2] != (3, 14):
        # 짝 표에는 배포본을 만드는 Python 3.14 바인딩만 있다. 다른 Python(CI 는 3.12)에서는
        # 설치된 바인딩을 표 사본에 더해 검사 로직만 본다.
        table = dict(table, **{bn.file_sha256(real): ("test binding", "0.0.0")})
    ok, msg = bn.check_binding_collected([("python_calamine/" + name, real, "EXTENSION"),
                                          ("excelmerge/_native.pyd", "x", "EXTENSION")], table)
    assert ok, msg
    assert table[bn.file_sha256(real)][1] in msg
    fake = tmp_path / name
    fake.write_bytes(b"not the paired binding")
    ok, msg = bn.check_binding_collected([("python_calamine/" + name, str(fake), "EXTENSION")], table)
    assert not ok and "not in READ_PAIRING" in msg
    ok, msg = bn.check_binding_collected([], table)
    assert not ok and "got 0" in msg
    ok, msg = bn.check_binding_collected([("python_calamine/" + name, real, "EXTENSION"),
                                          ("other/" + name, real, "EXTENSION")], table)
    assert not ok and "got 2" in msg
    ok, msg = bn.check_binding_collected([("python_calamine/" + name, str(tmp_path / "gone.pyd"), "EXTENSION")],
                                         table)
    assert not ok and "missing" in msg


def test_spec_runs_the_binding_guard():
    src = open(os.path.join(ROOT, "ExcelMerge.spec"), encoding="utf-8").read()
    i = src.index("check_binding_collected(a.binaries, _bn.read_pairing_table(SPECPATH))")
    assert src.rfind("if _REQUIRE_NATIVE:", 0, i) > src.index("a = Analysis(")

@pytest.mark.parametrize("destination,kind", [
    ("wrong_dir/{name}", "EXTENSION"),
    ("python_calamine/{name}", "DATA"),
    ("python_calamine/_python_calamine.bad.pyd", "EXTENSION"),
])
def test_binding_must_be_importable(destination, kind):
    from python_calamine import _python_calamine as binding
    path = binding.__file__
    toc = [(destination.format(name=os.path.basename(path)), path, kind)]
    assert not _bn().check_binding_collected(toc, native.READ_PAIRING)[0]


def test_final_native_substitution(tmp_path):
    bn = _bn()
    dest = "excelmerge/_native.pyd"
    file = tmp_path / dest
    file.parent.mkdir()
    file.write_bytes(b"approved native")
    sha = bn.file_sha256(file)
    assert bn.check_native_directory(tmp_path, dest, sha)[0]
    file.write_bytes(b"stale release")
    assert not bn.check_native_directory(tmp_path, dest, sha)[0]
