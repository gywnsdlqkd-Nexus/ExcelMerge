# -*- coding: utf-8 -*-
"""네이티브(Rust) 모듈 연결 — 설계 메모 v4 2장(호출 계약)의 파이썬 쪽.

`excelmerge._native` 는 이 모듈을 거쳐서만 쓴다.

모드(환경변수 EXCELMERGE_NATIVE, 저장 단위(Scope)를 만들 때 한 번 읽는다):
  "0"       off      : 네이티브를 불러오지도 부르지도 않는다.
  "1"       required : 네이티브가 반드시 있어야 한다. 거절(NOT_SURE)은 파이썬으로(집계),
                       모듈 없음·오래됨·호환 안 됨·실행 오류는 NativeRequiredError.
  "strict"  strict   : required 와 같고, 거절도 NativeRequiredError.
  그 외     auto     : 있으면 쓰고, 거절·없음·오래됨·호환 안 됨·오류면 파이썬으로(집계).

발견(discovery)은 프로세스마다 한 번, 잠금 아래에서 한다. 결과는 셋 중 하나로 갈린다:
  unavailable  : 불러오기 실패(파일 없음, DLL 오류)
  stale        : 소스가 있는 곳(개발 환경)에서 build_identity() 의 소스 해시가 지금 소스와 다름
  incompatible : build_identity() 가 없거나, API 수준을 모르거나, 인터프리터 버전·EXT_SUFFIX 가 다름

Scope 는 저장 하나(memo 2.1)의 모드 스냅샷·ID·작업별 집계를 갖는다. 네이티브 호출 한 번
(dispatch)은 attempts 를 하나 늘리고 끝 결과(completions · refused · unavailable · stale ·
incompatible · error) 중 정확히 하나를 늘린다(memo 2.2). 일부러 네이티브를 건너뛴 것은
bypass[이유] 로 따로 센다. 잠금은 네이티브 호출 동안 잡지 않는다.

패닉: Rust 쪽이 catch_unwind 로 `_native.NativeError`(RuntimeError)로 바꿔 올린다. 이 모듈은
그래도 pyo3 의 PanicException(BaseException 상속)을 이름으로 알아보고 오류로 다룬다.
KeyboardInterrupt · SystemExit · GeneratorExit 는 집계만 하고 그대로 올려 보낸다.
"""
import collections
import importlib.machinery
import importlib.util
import itertools
import logging
import os
import sys
import threading

log = logging.getLogger("excelmerge.native")

_ENV = "EXCELMERGE_NATIVE"
# 포트 스위치(읽기 설계 v2 8.1): 쉼표로 나눈 포트 묶음 이름. 꺼진 포트는 실패가 아니라 bypass("disabled").
_OPS_OFF_ENV = "EXCELMERGE_NATIVE_OPS_OFF"
KNOWN_API_LEVELS = frozenset({1})
# 읽기 작업(읽기 설계 v2 6·7장)과 포트 묶음. 묶음 이름이 EXCELMERGE_NATIVE_OPS_OFF 에 들어간다.
READ_OPS = frozenset({"read_open", "sheet_equal", "load_values"})
PORT_GROUPS = {"read_open": "read_equal", "sheet_equal": "read_equal", "load_values": "load_values"}
# 읽기 결과는 로더가 실제로 쓰는 python-calamine 바인딩과 같은 엔진일 때만 유효하다(읽기 설계 v2 4.3).
# 열쇠 = 불러온 바인딩 확장 파일(python_calamine._python_calamine)의 SHA-256,
# 값 = (사람이 읽는 바인딩 버전, 짝이 되는 calamine 버전 = build_identity()["calamine_version"]).
READ_PAIRING = {
    "c5f854af37814bd9131c889a4ad5dd27708bb8774775d816f8e3e52553a004d0": ("python-calamine 0.7.0", "0.35.0"),
}
OUTCOMES = ("completions", "refused", "unavailable", "stale", "incompatible", "error")
_REQUIRED = ("required", "strict")
_PASS_THROUGH = (KeyboardInterrupt, SystemExit, GeneratorExit)
_POSITIVE_INPUT = b'<row><c r="A1"/><c r="B1"/></row>'
_POSITIVE_ANSWER = 2


class NativeRequiredError(Exception):
    """모드 1 · strict 에서 네이티브가 없거나 실패했다(또는 strict 에서 거절했다).

    Exception 하위 클래스라 저장 워커의 오류 신호와 임시 파일 정리가 그대로 돈다.
    """


class NativeRefused(Exception):
    """파이썬 쪽 래퍼가 거절(NOT_SURE)을 알릴 때 쓴다. args[0] = 규칙 코드."""


class _UnsupportedPlaceholder(Exception):
    """네이티브 모듈이 없을 때의 NativeUnsupported 자리 — 아무 것도 이것을 올리지 않는다."""


class _Fallback:
    __slots__ = ()

    def __repr__(self):
        return "FALLBACK"

    def __bool__(self):
        return False


FALLBACK = _Fallback()      # dispatch() 가 "파이썬으로 하라" 를 돌려줄 때의 표식


def ops_off() -> frozenset:
    """EXCELMERGE_NATIVE_OPS_OFF 의 포트 묶음 이름 집합(공백 무시)."""
    return frozenset(p.strip() for p in os.environ.get(_OPS_OFF_ENV, "").split(",") if p.strip())


def mode() -> str:
    v = os.environ.get(_ENV, "")
    if v == "0":
        return "off"
    if v == "1":
        return "required"
    if v == "strict":
        return "strict"
    return "auto"


# ── 발견(프로세스당 한 번) ──────────────────────────────────────────────────

class Discovery:
    __slots__ = ("outcome", "module", "identity", "reason", "error")

    def __init__(self, outcome, module=None, identity=None, reason=None, error=None):
        self.outcome = outcome          # "loaded" | "unavailable" | "stale" | "incompatible"
        self.module = module
        self.identity = identity
        self.reason = reason
        self.error = error

    def __repr__(self):
        return "Discovery(%s, %s)" % (self.outcome, self.reason)


_disc_lock = threading.Lock()
_DISCOVERY = None
_build_native_mod = None


def _sources_dir():
    """개발 환경이면 native/ 소스 폴더, 아니면(얼린 앱·소스 없음) None."""
    if getattr(sys, "frozen", False):
        return None
    d = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "native")
    if os.path.isfile(os.path.join(d, "Cargo.toml")) and os.path.isfile(os.path.join(d, "build_native.py")):
        return d
    return None


def _source_hash(sources_dir):
    global _build_native_mod
    path = os.path.join(sources_dir, "build_native.py")
    if _build_native_mod is None or getattr(_build_native_mod, "__file__", None) != path:
        spec = importlib.util.spec_from_file_location("_excelmerge_build_native", path)
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
        _build_native_mod = mod
    return _build_native_mod.source_hash(sources_dir)


def classify(mod, sources_dir=None) -> Discovery:
    """불러온 모듈의 신원을 확인해 Discovery 를 만든다(순수 함수 — 시험에서 직접 부른다)."""
    bi = getattr(mod, "build_identity", None)
    if not callable(bi):
        return Discovery("incompatible", reason="build_identity() 없음")
    try:
        ident = dict(bi())
    except Exception as e:
        return Discovery("incompatible", reason="build_identity() 실패: %s" % e, error=e)
    if ident.get("api_level") not in KNOWN_API_LEVELS:
        return Discovery("incompatible", identity=ident,
                         reason="모르는 API 수준 %r" % ident.get("api_level"))
    want_py = "%d.%d" % sys.version_info[:2]
    if ident.get("python_version") != want_py:
        return Discovery("incompatible", identity=ident,
                         reason="인터프리터 %s 용 빌드(지금 %s)" % (ident.get("python_version"), want_py))
    want_ext = importlib.machinery.EXTENSION_SUFFIXES[0]
    if ident.get("ext_suffix") != want_ext:
        return Discovery("incompatible", identity=ident,
                         reason="EXT_SUFFIX %s(지금 %s)" % (ident.get("ext_suffix"), want_ext))
    if sources_dir:
        try:
            want = _source_hash(sources_dir)
        except Exception as e:
            return Discovery("stale", identity=ident, reason="소스 해시 계산 실패: %s" % e, error=e)
        if ident.get("source_hash") != want:
            return Discovery("stale", identity=ident,
                             reason="소스 해시 %s(지금 소스 %s)" % (ident.get("source_hash"), want))
    return Discovery("loaded", module=mod, identity=ident)


def _discover_uncached() -> Discovery:
    try:
        from . import _native as mod
    except (ImportError, OSError) as e:
        return Discovery("unavailable", reason="%s: %s" % (type(e).__name__, e), error=e)
    return classify(mod, _sources_dir())


def discover() -> Discovery:
    """프로세스당 한 번 발견하고 결과를 기억한다. 실패면 info 로그 한 번."""
    global _DISCOVERY
    with _disc_lock:
        if _DISCOVERY is None:
            d = _discover_uncached()
            if d.outcome != "loaded":
                log.info("native 모듈을 쓰지 않습니다(%s) — 파이썬 경로로 합니다: %s", d.outcome, d.reason)
            _DISCOVERY = d
        return _DISCOVERY


_READ_PAIRING = None        # (ok, reason) — 프로세스당 한 번, 읽기 작업을 처음 보낼 때 정한다


def _binding_sha256():
    """로더가 불러오는 python-calamine 바인딩 확장 파일의 (경로, SHA-256). 없으면 예외."""
    import hashlib
    from . import loaders
    cal = loaders._get_calamine()
    if cal is None:
        raise ImportError("python-calamine 을 불러오지 못함")
    path = cal._python_calamine.__file__
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return path, h.hexdigest()


def check_read_pairing(identity) -> tuple:
    """(ok, reason): 읽기 작업을 네이티브로 해도 되는가(읽기 설계 v2 4.3). 순수 판정 — 시험에서 직접 부른다."""
    try:
        path, sha = _binding_sha256()
    except Exception as e:
        return False, "python-calamine 바인딩 확인 실패: %s: %s" % (type(e).__name__, e)
    pair = READ_PAIRING.get(sha)
    if pair is None:
        return False, "짝 표에 없는 python-calamine 바인딩 %s (sha256 %s)" % (os.path.basename(path), sha[:12])
    got = (identity or {}).get("calamine_version")
    if got != pair[1]:
        return False, "native calamine %s ≠ %s 의 calamine %s" % (got, pair[0], pair[1])
    return True, "%s / calamine %s" % pair


def read_pairing(d=None) -> tuple:
    """프로세스당 한 번(발견 잠금 아래) check_read_pairing 결과를 기억해 돌려준다."""
    global _READ_PAIRING
    d = discover() if d is None else d
    with _disc_lock:
        if _READ_PAIRING is None:
            _READ_PAIRING = check_read_pairing(d.identity)
            if not _READ_PAIRING[0]:
                log.info("native 읽기를 쓰지 않습니다(incompatible) — 파이썬 경로로 합니다: %s", _READ_PAIRING[1])
        return _READ_PAIRING


def module(m=None):
    """쓸 수 있는 네이티브 모듈 또는 None(off · 발견 실패 + auto).

    required · strict 에서 발견에 실패하면 NativeRequiredError.
    """
    m = mode() if m is None else m
    if m == "off":
        return None
    d = discover()
    if d.outcome == "loaded":
        return d.module
    if m in _REQUIRED:
        raise NativeRequiredError("native 모듈 %s: %s" % (d.outcome, d.reason)) from d.error
    return None


class NativeFunction:
    """네이티브 함수 이름 — dispatch 때 불러온 모듈에서 찾는다(`native.order_clean` 처럼 쓴다)."""
    __slots__ = ("name",)

    def __init__(self, name):
        self.name = name

    def __repr__(self):
        return "native.%s" % self.name


def fn(name) -> NativeFunction:
    return NativeFunction(name)


def __getattr__(name):
    # Unsupported 는 모듈을 불러온 뒤에야 정해진다(PEP 562). 소문자 이름은 네이티브 함수 이름.
    if name == "Unsupported":
        d = _DISCOVERY
        return d.module.NativeUnsupported if d is not None and d.module is not None else _UnsupportedPlaceholder
    if not name.startswith("_") and name.islower():
        return NativeFunction(name)
    raise AttributeError(name)


# ── Scope: 저장 하나의 모드 스냅샷과 집계 ───────────────────────────────────

_count_lock = threading.Lock()
_scope_ids = itertools.count(1)
_recent = collections.deque(maxlen=64)
_totals = {}


def _new_op():
    return {"attempts": 0, "completions": 0, "refused": {}, "unavailable": 0, "stale": 0,
            "incompatible": 0, "error": {}, "bypass": {}}


def _bump(ops, op, key, sub=None):
    d = ops.setdefault(op, _new_op())
    if sub is None:
        d[key] += 1
    else:
        d[key][sub] = d[key].get(sub, 0) + 1


def _copy(ops):
    return {op: {k: (dict(v) if isinstance(v, dict) else v) for k, v in d.items()} for op, d in ops.items()}


def terminal_count(op_counters) -> int:
    """attempts 와 같아야 하는 끝 결과의 합."""
    c = op_counters
    return (c["completions"] + sum(c["refused"].values()) + c["unavailable"] + c["stale"]
            + c["incompatible"] + sum(c["error"].values()))


class Scope:
    """저장 하나(memo 2.1). 모드는 만들 때 한 번 읽는다.

    공개 모양: Scope(label) · Scope.standalone(label) · scope.mode · scope.scope_id ·
    scope.native_enabled() · scope.bypass(op, reason) · scope.dispatch(op, fn, *args) ·
    scope.counters() · scope.summary() · scope.finish().
    S1 은 이 모양을 유지한 채 넓힌다(작업별 기대 횟수 등).
    """

    def __init__(self, label="", mode_value=None, ops_off_value=None):
        self.mode = mode() if mode_value is None else mode_value
        # 포트 스위치도 만들 때 한 번 읽는다(읽기 설계 v2 8.1).
        self.ops_off = ops_off() if ops_off_value is None else frozenset(ops_off_value)
        self.scope_id = next(_scope_ids)
        self.label = label
        self._ops = {}
        self.finished = False

    @classmethod
    def standalone(cls, label="standalone"):
        return cls(label)

    def native_enabled(self) -> bool:
        return self.mode != "off"

    def port_enabled(self, op) -> bool:
        """포트 스위치로 꺼지지 않았는가(작업 이름 또는 그 묶음 이름)."""
        return op not in self.ops_off and PORT_GROUPS.get(op, op) not in self.ops_off

    def read_bypass_reason(self, op):
        """읽기 작업을 시도하지 않을 이유("off" · "disabled") 또는 None."""
        if self.mode == "off":
            return "off"
        if not self.port_enabled(op):
            return "disabled"
        return None

    def _count(self, op, key, sub=None):
        with _count_lock:
            _bump(self._ops, op, key, sub)
            _bump(_totals, op, key, sub)

    def bypass(self, op, reason):
        """네이티브를 일부러 시도하지 않았다(off · limit_nonpositive · io …). dispatch 가 아니다."""
        self._count(op, "bypass", reason)

    def dispatch(self, op, func, *args, refusal=None, requires=None):
        """네이티브 호출 한 번. 결과 또는 FALLBACK(파이썬으로 하라)을 돌려준다.

        func: NativeFunction / 함수 이름(str) — 불러온 모듈에서 찾아 func(*args) 로 부른다 —
              또는 callable(module, *args).
        refusal: 결과를 보고 거절이면 규칙 코드를, 아니면 None 을 돌려주는 함수(선택).
              네이티브가 NativeUnsupported 를, 래퍼가 NativeRefused 를 올려도 거절이다.
        """
        m = self.mode
        if m == "off":
            self.bypass(op, "off")
            return FALLBACK
        self._count(op, "attempts")
        d = discover()
        if d.outcome != "loaded":
            self._count(op, d.outcome)
            if m in _REQUIRED:
                raise NativeRequiredError("native %s: 모듈 %s: %s" % (op, d.outcome, d.reason)) from d.error
            return FALLBACK
        mod = d.module
        if op in READ_OPS:
            ok, reason = read_pairing(d)
            if not ok:
                self._count(op, "incompatible")
                if m in _REQUIRED:
                    raise NativeRequiredError("native %s: 읽기 짝 불일치: %s" % (op, reason))
                return FALLBACK
        if requires is not None and getattr(mod, requires, None) is None:
            # 호출 함수(callable)가 쓰는 모듈 함수가 없으면 incompatible(읽기 설계 v2 12.3)
            self._count(op, "incompatible")
            if m in _REQUIRED:
                raise NativeRequiredError("native %s: 모듈에 %s 이(가) 없음" % (op, requires))
            return FALLBACK
        if isinstance(func, (NativeFunction, str)):
            name = func.name if isinstance(func, NativeFunction) else func
            target = getattr(mod, name, None)
            if target is None:
                self._count(op, "incompatible")
                if m in _REQUIRED:
                    raise NativeRequiredError("native %s: 모듈에 %s 이(가) 없음" % (op, name))
                return FALLBACK
            call = lambda: target(*args)          # noqa: E731
        else:
            call = lambda: func(mod, *args)       # noqa: E731
        unsupported = getattr(mod, "NativeUnsupported", _UnsupportedPlaceholder)
        try:
            result = call()
            # V2-02: interpreting the result (the refusal detector) is part of the same
            # attempt, so a detector that raises gets exactly one terminal outcome too.
            code = refusal(result) if refusal is not None else None
        except (NativeRefused, unsupported) as e:
            return self._refused(op, m, str(e.args[0]) if e.args else "unspecified")
        except _PASS_THROUGH as e:
            self._count(op, "error", type(e).__name__)
            raise
        except Exception as e:
            return self._failed(op, m, e)
        except BaseException as e:
            if type(e).__name__ != "PanicException":
                self._count(op, "error", type(e).__name__)
                raise
            return self._failed(op, m, e)
        if code is not None:
            return self._refused(op, m, str(code))
        self._count(op, "completions")
        return result

    def _refused(self, op, m, code):
        self._count(op, "refused", code)
        if m == "strict":
            raise NativeRequiredError("native %s 거절(strict): %s" % (op, code))
        return FALLBACK

    def _failed(self, op, m, e):
        self._count(op, "error", type(e).__name__)
        if m in _REQUIRED:
            raise NativeRequiredError("native %s 실패: %s: %s" % (op, type(e).__name__, e)) from e
        log.warning("native %s 실패 — 파이썬 경로로 다시 합니다", op, exc_info=(type(e), e, e.__traceback__))
        return FALLBACK

    def counters(self) -> dict:
        with _count_lock:
            return _copy(self._ops)

    def summary(self) -> str:
        parts = []
        for op, c in sorted(self.counters().items()):
            extra = ["%s=%s" % (k, c[k]) for k in ("refused", "error", "bypass") if c[k]]
            extra += ["%s=%d" % (k, c[k]) for k in ("unavailable", "stale", "incompatible") if c[k]]
            parts.append("%s %d/%d%s" % (op, c["completions"], c["attempts"],
                                         (" " + " ".join(extra)) if extra else ""))
        return "native scope %d (%s, %s): %s" % (self.scope_id, self.label or "-", self.mode,
                                                  "; ".join(parts) or "no calls")

    def finish(self) -> str:
        """저장이 끝났을 때 주인이 부른다. 최근 목록에 올리고 한 줄 요약을 돌려준다."""
        line = self.summary()
        with _count_lock:
            if not self.finished:
                self.finished = True
                _recent.append({"scope_id": self.scope_id, "label": self.label, "mode": self.mode,
                                "counters": _copy(self._ops)})
        return line


def recent_scopes() -> list:
    """Snapshots of the finished scopes. V2-05: nested counters are deep-copied under the
    lock, so a caller that edits the returned dicts cannot change later reports."""
    with _count_lock:
        return [dict(s, counters=_copy(s["counters"])) for s in _recent]


def stats() -> dict:
    """프로세스 전체 합계(진단용)."""
    with _count_lock:
        return _copy(_totals)


def reset_stats() -> None:
    with _count_lock:
        _totals.clear()
        _recent.clear()


def call_with_fallback(name, native_call, py_call, scope=None):
    """native_call(module) 을 해 보고, FALLBACK 이면 py_call() 을 한다(독립 호출용)."""
    s = scope or Scope.standalone(name)
    r = s.dispatch(name, native_call)
    return py_call() if r is FALLBACK else r


# ── 자체 점검(--selfcheck)용 상태 ───────────────────────────────────────────

def describe() -> dict:
    """selfcheck JSON 의 native 항목(memo 1.5): mode · loaded · identity · positive_call.

    ok 는 이 항목이 자체 점검을 통과시키는지: off · auto 는 늘 True, required · strict 는
    모듈을 불러왔고 정답을 아는 호출(positive_call)이 맞을 때만 True.
    """
    m = mode()
    info = {"mode": m, "loaded": False, "discovery": None, "identity": None, "version": None,
            "positive_call": None, "reason": None, "ok": True}
    if m == "off":
        info["discovery"] = "off"
        info["reason"] = "EXCELMERGE_NATIVE=0"
        return info
    d = discover()
    info["discovery"] = d.outcome
    info["identity"] = d.identity
    info["reason"] = d.reason
    if d.outcome == "loaded":
        info["loaded"] = True
        try:
            info["version"] = d.module.version()
            info["positive_call"] = d.module.scan_len(_POSITIVE_INPUT) == _POSITIVE_ANSWER
            if not info["positive_call"]:
                info["reason"] = "정답을 아는 호출이 틀림"
        except Exception as e:
            info["positive_call"] = False
            info["reason"] = "%s: %s" % (type(e).__name__, e)
    if m in _REQUIRED:
        info["ok"] = bool(info["loaded"] and info["positive_call"])
    return info


def describe_line(info=None) -> str:
    """"native: loaded <version>" 또는 "native: fallback (<reason>)"."""
    info = describe() if info is None else info
    if info["loaded"] and info["positive_call"]:
        return "native: loaded %s" % info["version"]
    return "native: fallback (%s)" % info["reason"]
