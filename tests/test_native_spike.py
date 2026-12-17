# -*- coding: utf-8 -*-
"""네이티브(Rust) 모듈 1단계 연결 시험 — excelmerge/native.py 와 excelmerge/_native.

설계 메모 v4(00_작업관리/설계/save_native_design.md) 1장 · 2장과 검증 V1-01–V1-07:
  · 빌드 신원 build_identity() · release/test 변형 · 오래된 모듈
  · P4 GIL(Rust 원자 표식으로 잡은 구간, test 변형의 GIL 쥔 대조군)
  · P5 경계 비용(수치만 · test 변형)
  · P6 패닉 → _native.NativeError(Exception) · 고장 주입 훅(test 변형)
  · P7 모드 표(off · auto · 1 · strict) · 발견 결과(unavailable · stale · incompatible) ·
    Scope 의 모드 스냅샷과 호출마다 끝 결과 하나
  · 자체 점검 진입점(모드 1 · strict 에서 네이티브가 없으면 실패)
  · 릴리스 확인(verify_installed · check_collected) · 빌드 스크립트의 검증 후 교체

네이티브 모듈이 없으면: EXCELMERGE_NATIVE 가 1 · strict 면 실패, 아니면 그 시험만 건너뛴다.
모드 시험은 환경변수를 시험 안에서 직접 바꾸므로 바깥 모드와 관계없이 같은 개수가 돈다.
"""
import importlib.machinery
import importlib.util
import json
import logging
import os
import shutil
import subprocess
import sys
import threading
import time

import pytest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

from excelmerge import native  # noqa: E402

REQUIRED_OUTER = os.environ.get("EXCELMERGE_NATIVE") in ("1", "strict")
EXT = importlib.machinery.EXTENSION_SUFFIXES[0]


def _build_native_module():
    spec = importlib.util.spec_from_file_location(
        "_em_build_native_test", os.path.join(ROOT, "native", "build_native.py"))
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


BN = _build_native_module()


@pytest.fixture(scope="module")
def nat():
    try:
        from excelmerge import _native
    except ImportError as e:
        if REQUIRED_OUTER:
            pytest.fail("EXCELMERGE_NATIVE=%s 인데 네이티브 모듈이 없다: %s"
                        % (os.environ.get("EXCELMERGE_NATIVE"), e))
        pytest.skip("네이티브 모듈 없음(native/build_native.py 로 빌드): %s" % e)
    return _native


def _variant(nat):
    return dict(nat.build_identity()).get("variant")


@pytest.fixture
def test_variant(nat):
    if _variant(nat) != "test":
        pytest.skip("test 변형에서만(native/build_native.py --test-hooks)")
    return nat


@pytest.fixture
def loaded(nat, monkeypatch):
    """발견 결과를 '불러옴' 으로 고정한다(소스가 바뀌어 stale 이어도 계약 시험은 돈다)."""
    monkeypatch.setattr(native, "_DISCOVERY",
                        native.Discovery("loaded", module=nat, identity=dict(nat.build_identity())))
    return nat


@pytest.fixture
def capture_log():
    recs = []

    class H(logging.Handler):
        def emit(self, r):
            recs.append(r)

    h = H(level=logging.DEBUG)
    native.log.addHandler(h)
    yield recs
    native.log.removeHandler(h)


def _invariant(scope):
    for op, c in scope.counters().items():
        assert c["attempts"] == native.terminal_count(c), (op, c)


def _raise(exc):
    def f(_mod, *a):
        raise exc
    return f


# ── 빌드 신원 · 오래된 모듈 (V1-04) ─────────────────────────────────────────

IDENTITY_KEYS = {"api_level", "crate_version", "source_hash", "lock_hash", "rustc_hash",
                 "python_version", "ext_suffix", "target", "profile", "features", "variant",
                 "link_mode", "rustflags"}


def test_build_identity_fields(nat):
    ident = dict(nat.build_identity())
    assert IDENTITY_KEYS <= set(ident), IDENTITY_KEYS - set(ident)
    assert ident["api_level"] in native.KNOWN_API_LEVELS
    assert ident["target"] == "x86_64-pc-windows-gnu"
    assert ident["link_mode"] == "import-lib"
    assert ident["python_version"] == "%d.%d" % sys.version_info[:2]
    assert ident["ext_suffix"] == EXT
    assert ident["variant"] in ("release", "test", "debug")
    assert (ident["variant"] == "test") == ("test-hooks" in ident["features"].split(","))
    assert ident["source_hash"] in nat.version()


def test_identity_matches_current_inputs(nat):
    """1 · strict 에서만: 지금 소스 · lock · rustc · 인터프리터로 만든 빌드여야 한다."""
    if not REQUIRED_OUTER:
        pytest.skip("현재 입력 일치 검사는 EXCELMERGE_NATIVE=1 · strict 에서만")
    ident = dict(nat.build_identity())
    bad = BN.identity_mismatches(ident, BN.expected_identity(sys.executable, variant=ident["variant"]))
    assert not bad, bad
    assert native.discover().outcome == "loaded"


def test_release_variant_has_no_test_hooks(nat):
    if _variant(nat) != "release":
        pytest.skip("release 변형에서만")
    for name in ("panic_for_test", "busy_attached", "scan_ns"):
        assert not hasattr(nat, name), name


# ── P4 · GIL 해제 ──────────────────────────────────────────────────────────

def _ticks_while_active(nat, run_busy):
    """run_busy() 동안, Rust 표식(busy_active)이 True 였던 관찰 횟수(1ms 간격)."""
    ticks = [0]
    stop = threading.Event()
    ready = threading.Event()

    def counter():
        last = 0.0
        ready.set()
        while not stop.is_set():
            if nat.busy_active():
                t = time.perf_counter()
                if t - last >= 0.001:
                    ticks[0] += 1
                    last = t

    th = threading.Thread(target=counter, daemon=True)
    th.start()
    ready.wait(5)
    time.sleep(0.05)
    t0 = time.perf_counter()
    run_busy()
    took = time.perf_counter() - t0
    stop.set()
    th.join(5)
    assert took >= 0.3
    assert nat.busy_active() is False
    return ticks[0]


def test_p4_busy_releases_gil(nat):
    n = _ticks_while_active(nat, lambda: nat.busy(300))
    print("P4 detached observations: %d" % n)
    assert n >= 50, "busy 스핀 중 다른 스레드 진행 %d번" % n


def test_p4_negative_control_attached(test_variant):
    n = _ticks_while_active(test_variant, lambda: test_variant.busy_attached(300))
    assert n == 0, "GIL 을 쥔 스핀 중에 다른 스레드가 %d번 돌았다" % n


# ── P5 · 경계 비용(수치 보고용) ─────────────────────────────────────────────

def test_p5_scan_len_boundary_cost_reported(test_variant):
    nat = test_variant
    chunk = b'<row r="1"><c r="A1" t="s"><v>1</v></c><c r="B1"><v>2</v></c></row>'
    data = chunk * (50 * 1024 * 1024 // len(chunk))
    want = data.count(b"<c ")
    assert nat.scan_len(data) == want
    overheads = []
    for _ in range(5):
        t0 = time.perf_counter_ns()
        n, inner_ns = nat.scan_ns(data)
        wall = time.perf_counter_ns() - t0
        assert n == want
        overheads.append((wall - inner_ns) / 1e6)
    print("P5 boundary overhead ms (min of 5): %.4f  all=%s  size=%d"
          % (min(overheads), ["%.4f" % o for o in overheads], len(data)))


# ── P6 · 패닉과 고장 주입 (V1-05) ───────────────────────────────────────────

def test_p6_direct_panic_is_native_error(test_variant):
    nat = test_variant
    with pytest.raises(nat.NativeError) as ei:
        nat.panic_for_test()
    assert isinstance(ei.value, RuntimeError) and isinstance(ei.value, Exception)
    assert "panic" in str(ei.value)
    assert nat.scan_len(b"<c <c ") == 2              # 프로세스는 계속 돈다


@pytest.mark.parametrize("kind,exc_name", [("panic", "NativeError"), ("error", "NativeError"),
                                           ("refuse", "NativeUnsupported")])
def test_p6_fault_hook(test_variant, monkeypatch, kind, exc_name):
    nat = test_variant
    monkeypatch.setenv("EXCELMERGE_NATIVE_TEST_FAULT", "scan_len:" + kind)
    with pytest.raises(getattr(nat, exc_name)):
        nat.scan_len(b"<c ")
    monkeypatch.setenv("EXCELMERGE_NATIVE_TEST_FAULT", "other_op:" + kind)
    assert nat.scan_len(b"<c ") == 1


def test_native_error_is_runtime_error(nat):
    assert issubclass(nat.NativeError, RuntimeError)
    assert issubclass(nat.NativeUnsupported, Exception)


# ── P7 · 모드 표와 Scope (V1-01, V1-06) ─────────────────────────────────────

def test_p7_mode_values(monkeypatch):
    for v, want in (("0", "off"), ("1", "required"), ("strict", "strict"), ("", "auto"),
                    ("yes", "auto"), ("STRICT", "auto")):
        monkeypatch.setenv("EXCELMERGE_NATIVE", v)
        assert native.mode() == want
    monkeypatch.delenv("EXCELMERGE_NATIVE")
    assert native.mode() == "auto"


def test_required_error_is_exception():
    assert issubclass(native.NativeRequiredError, Exception)


def test_off_bypasses_without_discovery(monkeypatch):
    monkeypatch.setenv("EXCELMERGE_NATIVE", "0")
    monkeypatch.setattr(native, "_discover_uncached", lambda: pytest.fail("off 인데 발견을 시도"))
    monkeypatch.setattr(native, "_DISCOVERY", None)
    assert native.module() is None
    s = native.Scope("t")
    assert s.native_enabled() is False
    assert s.dispatch("op", native.scan_len, b"<c ") is native.FALLBACK
    c = s.counters()["op"]
    assert c["attempts"] == 0 and c["bypass"] == {"off": 1}
    assert native.call_with_fallback("op", lambda m: "native", lambda: "py") == "py"
    info = native.describe()
    assert info["mode"] == "off" and info["loaded"] is False and info["ok"] is True


@pytest.mark.parametrize("m", ["auto", "required", "strict"])
def test_completion_in_every_mode(loaded, monkeypatch, m):
    monkeypatch.setenv("EXCELMERGE_NATIVE", {"auto": "", "required": "1", "strict": "strict"}[m])
    s = native.Scope("t")
    assert s.mode == m
    assert s.dispatch("scan", native.scan_len, b"<c <c ") == 2
    assert s.dispatch("scan", "scan_len", b"<c ") == 1
    assert s.dispatch("scan", lambda mod, d: mod.scan_len(d), b"") == 0
    c = s.counters()["scan"]
    assert c["attempts"] == 3 and c["completions"] == 3
    _invariant(s)


@pytest.mark.parametrize("m,raises", [("auto", False), ("required", False), ("strict", True)])
@pytest.mark.parametrize("how", ["native_unsupported", "wrapper_refused", "refusal_detector"])
def test_refusal_by_mode(loaded, monkeypatch, m, raises, how):
    monkeypatch.setenv("EXCELMERGE_NATIVE", {"auto": "", "required": "1", "strict": "strict"}[m])
    s = native.Scope("t")
    if how == "native_unsupported":
        call = lambda: s.dispatch("op", _raise(loaded.NativeUnsupported("G.W9")))  # noqa: E731
    elif how == "wrapper_refused":
        call = lambda: s.dispatch("op", _raise(native.NativeRefused("G.W9")))      # noqa: E731
    else:
        call = lambda: s.dispatch("op", lambda mod: "G.W9", refusal=lambda r: r)    # noqa: E731
    if raises:
        with pytest.raises(native.NativeRequiredError):
            call()
    else:
        assert call() is native.FALLBACK
    c = s.counters()["op"]
    assert c["attempts"] == 1 and c["refused"] == {"G.W9": 1}
    _invariant(s)


class PanicException(BaseException):
    """pyo3_runtime.PanicException 흉내(이름으로 알아보는 방어 경로)."""


@pytest.mark.parametrize("m", ["auto", "required", "strict"])
@pytest.mark.parametrize("exc", [RuntimeError("boom"), PanicException("p"), ValueError("v")])
def test_error_by_mode(loaded, monkeypatch, capture_log, m, exc):
    monkeypatch.setenv("EXCELMERGE_NATIVE", {"auto": "", "required": "1", "strict": "strict"}[m])
    s = native.Scope("t")
    if m == "auto":
        assert s.dispatch("op", _raise(exc)) is native.FALLBACK
        assert [r.levelno for r in capture_log] == [logging.WARNING]
    else:
        with pytest.raises(native.NativeRequiredError) as ei:
            s.dispatch("op", _raise(exc))
        assert ei.value.__cause__ is exc
    assert s.counters()["op"]["error"] == {type(exc).__name__: 1}
    _invariant(s)


@pytest.mark.parametrize("m", ["auto", "required", "strict"])
def test_real_panic_through_dispatch(test_variant, loaded, monkeypatch, m):
    monkeypatch.setenv("EXCELMERGE_NATIVE", {"auto": "", "required": "1", "strict": "strict"}[m])
    s = native.Scope("t")
    if m == "auto":
        assert s.dispatch("op", native.panic_for_test) is native.FALLBACK
    else:
        with pytest.raises(native.NativeRequiredError) as ei:
            s.dispatch("op", native.panic_for_test)
        assert type(ei.value.__cause__).__name__ == "NativeError"
    assert s.counters()["op"]["error"] == {"NativeError": 1}


@pytest.mark.parametrize("exc", [KeyboardInterrupt, SystemExit, GeneratorExit])
def test_interpreter_control_exceptions_propagate(loaded, monkeypatch, exc):
    monkeypatch.delenv("EXCELMERGE_NATIVE", raising=False)
    s = native.Scope("t")
    with pytest.raises(exc):
        s.dispatch("op", _raise(exc()))
    assert s.counters()["op"]["error"] == {exc.__name__: 1}
    _invariant(s)


def test_missing_function_is_incompatible(loaded, monkeypatch):
    monkeypatch.delenv("EXCELMERGE_NATIVE", raising=False)
    s = native.Scope("t")
    assert s.dispatch("op", native.no_such_function) is native.FALLBACK
    assert s.counters()["op"]["incompatible"] == 1
    monkeypatch.setenv("EXCELMERGE_NATIVE", "1")
    with pytest.raises(native.NativeRequiredError):
        native.Scope("t").dispatch("op", native.no_such_function)


def test_mode_snapshot_per_scope(loaded, monkeypatch):
    monkeypatch.setenv("EXCELMERGE_NATIVE", "strict")
    s = native.Scope("save")
    sid = s.scope_id
    monkeypatch.setenv("EXCELMERGE_NATIVE", "0")
    assert s.mode == "strict" and s.native_enabled()
    with pytest.raises(native.NativeRequiredError):
        s.dispatch("op", _raise(loaded.NativeUnsupported("X")))   # strict 그대로
    assert s.dispatch("scan", native.scan_len, b"<c ") == 1
    assert s.scope_id == sid
    assert native.Scope("next").mode == "off"


def test_scope_finish_and_recent(loaded, monkeypatch):
    monkeypatch.delenv("EXCELMERGE_NATIVE", raising=False)
    s = native.Scope("two-way A->B")
    s.dispatch("scan", native.scan_len, b"<c ")
    s.bypass("scan", "io")
    line = s.finish()
    assert "scan 1/1" in line and "bypass" in line
    rec = [r for r in native.recent_scopes() if r["scope_id"] == s.scope_id]
    assert rec and rec[0]["counters"]["scan"]["completions"] == 1
    s.finish()
    assert len([r for r in native.recent_scopes() if r["scope_id"] == s.scope_id]) == 1


def test_scope_counters_thread_safe(loaded, monkeypatch):
    monkeypatch.delenv("EXCELMERGE_NATIVE", raising=False)
    s = native.Scope("t")

    def work():
        for _ in range(200):
            s.dispatch("scan", native.scan_len, b"<c ")

    ths = [threading.Thread(target=work) for _ in range(8)]
    for t in ths:
        t.start()
    for t in ths:
        t.join()
    c = s.counters()["scan"]
    assert c["attempts"] == c["completions"] == 1600


# ── 발견 결과: unavailable · stale · incompatible (V1-06) ───────────────────

class _FakeMod:
    def __init__(self, ident):
        self._ident = ident

    def build_identity(self):
        if isinstance(self._ident, Exception):
            raise self._ident
        return dict(self._ident)


def _good_ident(**over):
    d = {"api_level": 1, "python_version": "%d.%d" % sys.version_info[:2], "ext_suffix": EXT,
         "source_hash": "000000000000"}
    d.update(over)
    return d


def _copy_sources(tmp_path):
    dst = tmp_path / "native"
    shutil.copytree(os.path.join(ROOT, "native"), str(dst),
                    ignore=shutil.ignore_patterns("target", "__pycache__"))
    return str(dst)


@pytest.mark.parametrize("mod,outcome", [
    (object(), "incompatible"),                                     # build_identity 없음
    (_FakeMod(RuntimeError("x")), "incompatible"),
    (_FakeMod(_good_ident(api_level=999)), "incompatible"),
    (_FakeMod(_good_ident(python_version="3.13")), "incompatible"),
    (_FakeMod(_good_ident(ext_suffix=".cp313-win_amd64.pyd")), "incompatible"),
    (_FakeMod(_good_ident()), "loaded"),                            # 소스 없음 → 해시 비교 안 함
])
def test_classify(mod, outcome):
    assert native.classify(mod, None).outcome == outcome


def test_classify_stale_and_fresh(tmp_path):
    src = _copy_sources(tmp_path)
    want = BN.source_hash(src)
    assert native.classify(_FakeMod(_good_ident(source_hash=want)), src).outcome == "loaded"
    assert native.classify(_FakeMod(_good_ident(source_hash="ffffffffffff")), src).outcome == "stale"


@pytest.mark.parametrize("outcome", ["unavailable", "stale", "incompatible"])
@pytest.mark.parametrize("m", ["auto", "required", "strict"])
def test_discovery_outcome_by_mode(monkeypatch, outcome, m):
    monkeypatch.setenv("EXCELMERGE_NATIVE", {"auto": "", "required": "1", "strict": "strict"}[m])
    monkeypatch.setattr(native, "_DISCOVERY", native.Discovery(outcome, reason="test"))
    s = native.Scope("t")
    for _ in range(2):
        if m == "auto":
            assert s.dispatch("op", native.scan_len, b"<c ") is native.FALLBACK
        else:
            with pytest.raises(native.NativeRequiredError):
                s.dispatch("op", native.scan_len, b"<c ")
    c = s.counters()["op"]
    assert c["attempts"] == 2 and c[outcome] == 2            # 호출마다 따로 집계
    _invariant(s)
    if m == "auto":
        assert native.module() is None
    else:
        with pytest.raises(native.NativeRequiredError):
            native.module()


_PROBE = r'''
import json, logging, os, sys
sys.path.insert(0, sys.argv[1])
recs = []
class H(logging.Handler):
    def emit(self, r):
        recs.append([r.levelname, r.getMessage()])
lg = logging.getLogger("excelmerge.native")
lg.addHandler(H()); lg.setLevel(logging.DEBUG)
import excelmerge
from excelmerge import native
out = {"pkg": excelmerge.__file__, "mode": native.mode()}
s = native.Scope("probe")
try:
    out["module_none"] = native.module() is None
    out["results"] = [repr(s.dispatch("scan", native.scan_len, b"<c ")) for _ in range(2)]
except Exception as e:
    out["raised"] = type(e).__name__
out["discovery"] = native.discover().outcome if out["mode"] != "off" else "off"
out["counters"] = s.counters()
out["describe"] = native.describe()
out["logs"] = recs
print(json.dumps(out, default=str))
'''


def _run_pkg_copy(tmp_path, env_value, with_pyd=False, stale_sources=False):
    """패키지 사본(__init__.py · native.py, 필요하면 .pyd 와 바꾼 소스)으로 새 프로세스."""
    pkg = tmp_path / "excelmerge"
    pkg.mkdir()
    for n in ("__init__.py", "native.py"):
        shutil.copyfile(os.path.join(ROOT, "excelmerge", n), str(pkg / n))
    if with_pyd:
        shutil.copyfile(os.path.join(ROOT, "excelmerge", "_native" + EXT), str(pkg / ("_native" + EXT)))
    if stale_sources:
        src = _copy_sources(tmp_path)
        with open(os.path.join(src, "src", "lib.rs"), "a", encoding="utf-8") as f:
            f.write("\n// changed\n")
    env = dict(os.environ)
    env.pop("EXCELMERGE_NATIVE", None)
    if env_value is not None:
        env["EXCELMERGE_NATIVE"] = env_value
    out = subprocess.run([sys.executable, "-X", "utf8", "-I", "-c", _PROBE, str(tmp_path)],
                         capture_output=True, text=True, env=env, timeout=120)
    assert out.returncode == 0, out.stderr
    res = json.loads(out.stdout.strip().splitlines()[-1])
    assert os.path.dirname(res["pkg"]) == str(pkg)
    return res


@pytest.mark.parametrize("env_value", ["1", "strict"])
def test_p7_required_without_pyd_raises(tmp_path, env_value):
    res = _run_pkg_copy(tmp_path, env_value)
    assert res["raised"] == "NativeRequiredError"
    assert res["discovery"] == "unavailable"
    assert res["describe"]["ok"] is False and res["describe"]["loaded"] is False


def test_p7_auto_without_pyd_falls_back_counted_one_log(tmp_path):
    res = _run_pkg_copy(tmp_path, None)
    assert res["module_none"] is True
    assert res["results"] == ["FALLBACK", "FALLBACK"]
    c = res["counters"]["scan"]
    assert c["attempts"] == 2 and c["unavailable"] == 2
    assert [lv for lv, _m in res["logs"]] == ["INFO"]
    assert res["describe"]["ok"] is True


def test_p7_off_without_pyd(tmp_path):
    res = _run_pkg_copy(tmp_path, "0")
    assert res["module_none"] is True and res["counters"]["scan"]["bypass"] == {"off": 2}
    assert res["logs"] == []


def test_p7_stale_end_to_end(nat, tmp_path):
    res = _run_pkg_copy(tmp_path, None, with_pyd=True, stale_sources=True)
    assert res["discovery"] == "stale"
    assert res["counters"]["scan"]["stale"] == 2
    second = tmp_path / "strict"
    second.mkdir()
    res2 = _run_pkg_copy(second, "strict", with_pyd=True, stale_sources=True)
    assert res2["raised"] == "NativeRequiredError" and res2["discovery"] == "stale"


def test_describe_loaded(loaded, monkeypatch):
    monkeypatch.setenv("EXCELMERGE_NATIVE", "strict")
    info = native.describe()
    assert info["loaded"] is True and info["positive_call"] is True and info["ok"] is True
    assert info["identity"]["variant"] in ("release", "test", "debug")
    assert native.describe_line(info) == "native: loaded %s" % loaded.version()


# ── 자체 점검 진입점 (V1-02) ────────────────────────────────────────────────

def _xlsx_pair(d):
    import openpyxl

    def x(path, rows):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Data"
        for r in rows:
            ws.append(r)
        wb.save(path)

    a, b = os.path.join(d, "a.xlsx"), os.path.join(d, "b.xlsx")
    x(a, [["ID", "Desc", "Num"], ["k1", "old", 10], ["k2", "same", 20]])
    x(b, [["ID", "Desc", "Num"], ["k1", "new", 11], ["k2", "same", 20], ["k3", "row", 30]])
    return a, b


_SELFCHECK = r'''
import sys
sys.path.insert(0, sys.argv[1])
from excelmerge import selfcheck
selfcheck.isolate_environment()
sys.exit(selfcheck.main(["ExcelMerge", "--selfcheck"] + sys.argv[2:5]))
'''


@pytest.mark.parametrize("env_value,want_rc", [("1", 1), ("strict", 1), ("0", 0)])
def test_selfcheck_entry_without_native(tmp_path, env_value, want_rc):
    """.pyd 가 없는 패키지 사본으로 실제 진입점을 돌린다: 1 · strict 는 실패, 0 은 통과."""
    root = tmp_path / "app"
    shutil.copytree(os.path.join(ROOT, "excelmerge"), str(root / "excelmerge"),
                    ignore=shutil.ignore_patterns("__pycache__", "_native*"))
    if os.path.isdir(os.path.join(ROOT, "images")):
        shutil.copytree(os.path.join(ROOT, "images"), str(root / "images"))
    a, b = _xlsx_pair(str(tmp_path))
    out_json = str(tmp_path / "result.json")
    env = dict(os.environ)
    env["EXCELMERGE_NATIVE"] = env_value
    env["QT_QPA_PLATFORM"] = "offscreen"
    r = subprocess.run([sys.executable, "-X", "utf8", "-I", "-c", _SELFCHECK, str(root), a, b, out_json],
                       capture_output=True, text=True, env=env, timeout=300)
    res = json.load(open(out_json, encoding="utf-8"))
    assert r.returncode == want_rc, (r.returncode, r.stderr[-2000:], res.get("native"))
    assert list(res)[0] == "native"
    assert res["native"]["loaded"] is False
    assert res["ok"] is (want_rc == 0)
    bad = [c for c in res["checks"] if not c["ok"]]
    if want_rc == 0:
        assert not bad, bad
    else:
        # S1 (B2): saves dispatch to native, so in 1/strict without the module the save
        # checks fail with NativeRequiredError "모듈 unavailable" (memo 2.1) instead of
        # passing on Python. Every other check still passes.
        assert any("unavailable" in str(c["detail"]) for c in bad), bad


@pytest.mark.parametrize("env_value", ["1", "strict", ""])
def test_selfcheck_entry_with_native(loaded, monkeypatch, tmp_path, qapp, env_value):
    from excelmerge import selfcheck
    monkeypatch.setenv("EXCELMERGE_NATIVE", env_value)
    monkeypatch.setattr(selfcheck, "run_checks",
                        lambda a, b, w: [{"name": "stub", "ok": True, "detail": ""}])
    out_json = str(tmp_path / "r.json")
    assert selfcheck.main(["x", "--selfcheck", "a.xlsx", "b.xlsx", out_json]) == 0
    res = json.load(open(out_json, encoding="utf-8"))
    n = res["native"]
    assert n["loaded"] is True and n["positive_call"] is True and n["identity"]["api_level"] == 1
    assert res["ok"] is True


def test_selfcheck_entry_positive_call_failure(loaded, monkeypatch, tmp_path, qapp):
    from excelmerge import selfcheck
    monkeypatch.setenv("EXCELMERGE_NATIVE", "1")
    monkeypatch.setattr(native, "_POSITIVE_ANSWER", 999)
    monkeypatch.setattr(selfcheck, "run_checks",
                        lambda a, b, w: [{"name": "stub", "ok": True, "detail": ""}])
    out_json = str(tmp_path / "r.json")
    assert selfcheck.main(["x", "--selfcheck", "a.xlsx", "b.xlsx", out_json]) == 1
    assert json.load(open(out_json, encoding="utf-8"))["native"]["positive_call"] is False


# ── 릴리스 확인: verify_installed · check_collected (V1-03, V1-04) ───────────

def _fake_repo(tmp_path, with_pyd=True, extra=None, touch_src=False):
    repo = tmp_path / "repo"
    pkg = repo / "excelmerge"
    pkg.mkdir(parents=True)
    shutil.copyfile(os.path.join(ROOT, "excelmerge", "__init__.py"), str(pkg / "__init__.py"))
    shutil.copytree(os.path.join(ROOT, "native"), str(repo / "native"),
                    ignore=shutil.ignore_patterns("target", "__pycache__"))
    if with_pyd:
        shutil.copyfile(os.path.join(ROOT, "excelmerge", "_native" + EXT), str(pkg / ("_native" + EXT)))
    if extra:
        (pkg / extra).write_bytes(b"x")
    if touch_src:
        with open(str(repo / "native" / "src" / "lib.rs"), "a", encoding="utf-8") as f:
            f.write("\n// changed\n")
    return str(repo)


def _fresh(nat):
    return dict(nat.build_identity())["source_hash"] == BN.source_hash()


def test_guard_accepts_fresh_release_module(nat, tmp_path):
    if _variant(nat) != "release":
        pytest.skip("release 변형에서만")
    if not _fresh(nat):
        pytest.skip("빌드된 모듈이 지금 소스보다 오래됐다(native/build_native.py 재실행)")
    ok, msg, info = BN.verify_installed(sys.executable, _fake_repo(tmp_path))
    assert ok, msg
    assert info["dest"] == "excelmerge/_native" + EXT and len(info["sha256"]) == 64


def test_guard_rejects_test_variant(nat, tmp_path):
    """소스 · ABI 가 같아도 test 변형은 릴리스 확인을 통과하지 못한다(R2-09)."""
    if _variant(nat) != "test":
        pytest.skip("test 변형에서만")
    if not _fresh(nat):
        pytest.skip("빌드된 모듈이 지금 소스보다 오래됐다")
    ok, msg, _ = BN.verify_installed(sys.executable, _fake_repo(tmp_path))
    assert not ok and "variant" in msg and "'test'" in msg, msg


@pytest.mark.parametrize("case,needle", [
    ("missing", "expected"),
    ("stale", "source_hash"),
    ("extra", "unexpected"),
])
def test_guard_rejects(nat, tmp_path, case, needle):
    repo = _fake_repo(tmp_path, with_pyd=(case != "missing"),
                      extra="_native.cp313-win_amd64.pyd" if case == "extra" else None,
                      touch_src=(case == "stale"))
    ok, msg, _ = BN.verify_installed(sys.executable, repo)
    assert not ok and needle in msg, msg


def test_guard_identity_mismatch_names_each_input():
    exp = {"source_hash": "a", "lock_hash": "b", "rustc_hash": "c", "python_version": "3.14",
           "ext_suffix": EXT, "target": "x86_64-pc-windows-gnu", "variant": "release",
           "profile": "release", "features": "-", "link_mode": "import-lib", "rustflags": "-"}
    ok_ident = dict(exp, api_level=1)
    assert BN.identity_mismatches(ok_ident, exp) == []
    for k in exp:
        bad = BN.identity_mismatches(dict(ok_ident, **{k: "other"}), exp)
        assert len(bad) == 1 and bad[0].startswith(k + ":"), (k, bad)
    assert BN.identity_mismatches(dict(ok_ident, api_level=2), exp)


def _toc_file(tmp_path, name, data):
    p = tmp_path / name
    p.write_bytes(data)
    return str(p)


def test_check_collected_toc(tmp_path):
    good = _toc_file(tmp_path, "_native" + EXT, b"good")
    sha = BN.file_sha256(good)
    dest = "excelmerge/_native" + EXT
    other = ("PyQt5\\Qt5Core.dll", str(tmp_path / "x.dll"), "BINARY")
    ok, msg = BN.check_collected([other, ("excelmerge\\_native" + EXT, good, "EXTENSION")], dest, sha)
    assert ok, msg
    # 다른 태그 하나만 있음
    wrong = _toc_file(tmp_path, "_native.cp313-win_amd64.pyd", b"good")
    ok, msg = BN.check_collected([("excelmerge\\_native.cp313-win_amd64.pyd", wrong, "EXTENSION")], dest, sha)
    assert not ok and "expected" in msg
    # 중복
    ok, msg = BN.check_collected([("excelmerge\\_native" + EXT, good, "EXTENSION"),
                                  ("_native" + EXT, good, "BINARY")], dest, sha)
    assert not ok and "exactly one" in msg
    # 내용이 다른 파일
    bad = _toc_file(tmp_path, "evil" + EXT, b"evil")
    ok, msg = BN.check_collected([("excelmerge\\_native" + EXT, bad, "EXTENSION")], dest, sha)
    assert not ok and "sha256" in msg
    # 없음
    ok, msg = BN.check_collected([other], dest, sha)
    assert not ok and "got 0" in msg


# ── 빌드 스크립트: 검증한 뒤에만 교체 (V1-07) ────────────────────────────────

def test_install_rejected_artifact_keeps_working_extension(nat, tmp_path):
    repo = _fake_repo(tmp_path)
    dest = os.path.join(repo, "excelmerge", "_native" + EXT)
    before = BN.file_sha256(dest)
    junk = _toc_file(tmp_path, "junk.dll", b"MZ not a real module")
    with pytest.raises(Exception):
        BN.install(junk, sys.executable, repo, _variant(nat))
    # pefile 이 거절하든 검증이 실패하든, 설치된 파일은 그대로다
    assert BN.file_sha256(dest) == before


def test_install_rejects_wrong_variant_without_replacing(nat, tmp_path):
    if not _fresh(nat):
        pytest.skip("빌드된 모듈이 지금 소스보다 오래됐다")
    repo = _fake_repo(tmp_path)
    dest = os.path.join(repo, "excelmerge", "_native" + EXT)
    with open(dest, "wb") as f:
        f.write(b"previous working build")
    other = "release" if _variant(nat) == "test" else "test"
    rc, msg = BN.install(os.path.join(ROOT, "excelmerge", "_native" + EXT), sys.executable, repo, other)
    assert rc == 5 and "left unchanged" in msg, msg
    assert open(dest, "rb").read() == b"previous working build"


def test_install_valid_artifact_replaces_and_removes_other_tags(nat, tmp_path):
    if not _fresh(nat):
        pytest.skip("빌드된 모듈이 지금 소스보다 오래됐다")
    repo = _fake_repo(tmp_path, with_pyd=False, extra="_native.cp313-win_amd64.pyd")
    rc, msg = BN.install(os.path.join(ROOT, "excelmerge", "_native" + EXT), sys.executable, repo,
                         _variant(nat))
    assert rc == 0, msg
    names = sorted(n for n in os.listdir(os.path.join(repo, "excelmerge")) if n.startswith("_native"))
    assert names == ["_native" + EXT]



# ── V2 re-check fixes (B2 phase B: single writer of the native code) ──────────

def test_v2_01_guard_compares_crate_version_and_effective_rustflags(tmp_path):
    """V2-01: one rustflags policy; the guard compares crate_version and the rustflags id
    even when a .cargo/config.toml exists (the builder overrides config rustflags)."""
    nd = tmp_path / "native"
    shutil.copytree(os.path.join(ROOT, "native"), str(nd),
                    ignore=shutil.ignore_patterns("target", "__pycache__"))
    (nd / ".cargo").mkdir()
    (nd / ".cargo" / "config.toml").write_text('[build]\nrustflags = ["-C", "target-cpu=native"]\n')
    exp = BN.expected_identity(sys.executable, str(nd), "release")
    assert exp["rustflags"] == BN.rustflags_id() == "-"
    assert exp["crate_version"] == BN.crate_version(str(nd))
    ident = dict(exp, api_level=1)
    assert BN.identity_mismatches(ident, exp) == []
    other_flags = BN.rustflags_id(("-C", "target-cpu=native"))
    assert other_flags != "-"
    bad = BN.identity_mismatches(dict(ident, rustflags=other_flags), exp)
    assert len(bad) == 1 and bad[0].startswith("rustflags:"), bad
    bad = BN.identity_mismatches(dict(ident, crate_version="9.9.9"), exp)
    assert len(bad) == 1 and bad[0].startswith("crate_version:"), bad


def test_v2_01_cargo_env_applies_the_policy():
    env = BN.cargo_env(sys.executable, base={"RUSTFLAGS": "-C target-cpu=native", "PATH": "x"})
    assert "RUSTFLAGS" not in env
    assert env["CARGO_ENCODED_RUSTFLAGS"] == BN.encoded_rustflags() == ""
    assert BN.rustflags_id(()) == "-"
    # the same FNV-1a id build.rs embeds for non-empty flags
    assert BN.rustflags_id(("-C", "x")) == "%016x" % BN._fnv1a("-C\x1fx".encode())


def test_v2_01_installed_module_matches_policy(nat):
    ident = dict(nat.build_identity())
    assert ident["rustflags"] == BN.rustflags_id()
    assert ident["crate_version"] == BN.crate_version()


@pytest.mark.parametrize("m", ["", "1", "strict"])
def test_v2_02_raising_refusal_detector_is_one_error_outcome(loaded, monkeypatch, m):
    """V2-02: the detector runs inside the attempt: one terminal outcome (error), auto
    falls back, 1 and strict raise NativeRequiredError."""
    monkeypatch.setenv("EXCELMERGE_NATIVE", m)
    sc = native.Scope("detector")

    def detector(result):
        raise ValueError("unexpected status shape")

    if m == "":
        assert sc.dispatch("scan_len", "scan_len", b"<c ", refusal=detector) is native.FALLBACK
    else:
        with pytest.raises(native.NativeRequiredError):
            sc.dispatch("scan_len", "scan_len", b"<c ", refusal=detector)
    c = sc.counters()["scan_len"]
    assert c["attempts"] == 1 and native.terminal_count(c) == 1, c
    assert c["error"] == {"ValueError": 1} and c["completions"] == 0, c


def test_v2_03_overlapping_installs_publish_their_own_bytes(tmp_path, monkeypatch):
    """V2-03: a release install that validates while a test install runs completely in
    between still publishes its own validated bytes (private stage and temp files)."""
    repo = _fake_repo(tmp_path, with_pyd=False)
    rel = _toc_file(tmp_path, "rel.dll", b"release payload")
    tst = _toc_file(tmp_path, "tst.dll", b"test payload")
    release_validating, test_done = threading.Event(), threading.Event()

    def fake_validate(pyd, py, pkg_parent, native_dir, variant):
        if variant == "release":
            release_validating.set()
            assert test_done.wait(60)
        return True, "ok", {"identity": {"variant": variant}, "version": variant}

    monkeypatch.setattr(BN, "validate", fake_validate)
    out = {}
    t = threading.Thread(target=lambda: out.__setitem__(
        "release", BN.install(rel, sys.executable, repo, "release")))
    t.start()
    assert release_validating.wait(60)
    out["test"] = BN.install(tst, sys.executable, repo, "test")
    test_done.set()
    t.join(60)
    dest = os.path.join(repo, "excelmerge", "_native" + EXT)
    assert out["test"][0] == 0 and BN.file_sha256(tst) in out["test"][1], out
    assert out["release"][0] == 0 and BN.file_sha256(rel) in out["release"][1], out
    assert open(dest, "rb").read() == b"release payload"
    left = [n for n in os.listdir(os.path.join(repo, "excelmerge")) if ".tmp" in n]
    assert left == []
    assert not os.path.exists(os.path.join(repo, "native", "target", "install.lock"))


def test_v2_04_every_exported_body_is_guarded():
    """V2-04 (source check): every #[pyfunction] body and the module init run inside
    guarded() (directly, or through s1_py run(), which calls crate::guarded)."""
    import re
    for name in ("lib.rs", "s1_py.rs"):
        src = open(os.path.join(ROOT, "native", "src", name), encoding="utf-8").read()
        for m in re.finditer(r"#\[pyfunction\][^{]*?fn (\w+)[^{]*\{(.*?)\n\}", src, re.S):
            body = m.group(2)
            assert "guarded(" in body or "run(py," in body, (name, m.group(1))
        if name == "lib.rs":
            init = src[src.index("#[pymodule]"):]
            assert 'guarded("module_init"' in init
    s1 = open(os.path.join(ROOT, "native", "src", "s1_py.rs"), encoding="utf-8").read()
    assert "crate::guarded(op" in s1


def test_v2_04_simple_exports_still_answer(nat):
    assert isinstance(nat.version(), str)
    assert dict(nat.build_identity())["api_level"] == 1
    assert nat.busy_active() is False


def test_v2_05_recent_scopes_are_deep_snapshots(loaded, monkeypatch):
    monkeypatch.setenv("EXCELMERGE_NATIVE", "")
    native.reset_stats()
    sc = native.Scope("snap")
    sc.dispatch("scan_len", "scan_len", b"<c ")
    sc.finish()
    got = native.recent_scopes()
    got[-1]["counters"]["scan_len"]["completions"] = 99
    got[-1]["counters"]["scan_len"]["error"]["X"] = 1
    again = native.recent_scopes()[-1]["counters"]["scan_len"]
    assert again["completions"] == 1 and again["error"] == {}
    assert sc.counters()["scan_len"]["completions"] == 1
