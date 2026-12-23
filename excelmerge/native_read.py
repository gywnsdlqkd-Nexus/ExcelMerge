# -*- coding: utf-8 -*-
"""시트 비교는 모든 피연산자가 비교 내내 콜드일 때만 네이티브 판정을 사용한다.

폴더에서는 한 시트만 웜이어도 전체를 원래 순서로 읽는다. 탭 비교에서는 콜드 시트의
값을 LRU에 넣지 않으므로 이후 시트에 예전 값이 남을 수 있다. 이 차이는 파일 내용이
수정 시각을 유지한 채 바뀌었을 때만 비교 결과에 나타난다. 폴더 비교도 네이티브로
끝나면 값 캐시를 채우지 않으므로, 다음 호출에서 이전 파이썬 비교와 다른 값이 남을 수 있다.

완료된 네이티브 판정은 호출 중 한 시점에 디스크에서 읽은 바이트를 비교한다. 수정 시각을
유지하며 내용을 바꾸면 1fabaa7은 이전 호출 또는 겹쳐 실행 중인 호출에서 이미 읽은 값을
사용할 수 있다. 그 경우 두 판정은 다를 수 있다.
"""
from contextlib import ExitStack, contextmanager
import logging
import os

from . import native
from .loaders import (EXCEL_EXTS, has_escaped_results, list_sheet_names, python_cache_misses,
                      same_uncached_formulas, watch_sheet_loads)

log = logging.getLogger("excelmerge.native")

NATIVE_EXTS = (".xlsx", ".xlsm")


def native_ext(path) -> bool:
    return bool(path) and os.path.splitext(str(path))[1].lower() in NATIVE_EXTS


def _read_open(mod, paths):
    paths = list(paths)
    for p in paths:                                   # T9: str · os.PathLike · None(쪽 없음)만
        if p is not None and not isinstance(p, (str, os.PathLike)):
            raise native.NativeRefused("R.arg")
    return mod.read_open(paths)


def _sheet_equal(mod, handle, name, ref):
    if name is not None and not isinstance(name, str):
        raise native.NativeRefused("R.arg")
    r = handle.sheet_equal(name, ref)
    if not isinstance(r, bool):
        raise native.NativeRefused("R.result")
    return r


def _close(handle):
    try:
        handle.close()
    except Exception:  # noqa: BLE001 - 닫기 실패는 판정에 영향이 없다
        log.warning("native read handle close 실패", exc_info=True)


@contextmanager
def _comparison(paths, names, scope, ref, *, whole_book):
    with ExitStack() as stack:
        reason_for = stack.enter_context(watch_sheet_loads(paths, names, whole_book=whole_book))
        handle = None

        def compare(name):
            nonlocal handle
            reason = reason_for(name)
            if reason is None and handle is None:
                handle = scope.dispatch("read_open", _read_open, paths, requires="read_open")
                if handle is not native.FALLBACK:
                    stack.callback(_close, handle)
                reason = reason_for(name, opened=True)
            if reason is None and handle is not native.FALLBACK:
                result = scope.dispatch("sheet_equal", _sheet_equal, handle, name, ref)
                reason = reason_for(name)
                if reason is None:
                    return result
            if reason is not None:
                scope.bypass("sheet_equal", reason)
            return native.FALLBACK

        yield compare


def _bypass_reason(scope, paths):
    reason = scope.read_bypass_reason("read_open")
    if reason is None:
        present = [p for p in paths if p]
        if not present or not all(native_ext(p) for p in present):
            reason = "ext"
    return reason


def content_equal(path_a, path_b, oracle, native_scope=None) -> bool:
    """folder_compare.content_equal 의 네이티브 앞단. oracle = _content_equal_py(1fabaa7 본문)."""
    ext = os.path.splitext(path_a)[1].lower()
    if ext not in EXCEL_EXTS:
        return oracle(path_a, path_b)                       # json/uasset/csv: 원래대로
    scope = native_scope if native_scope is not None else native.Scope.standalone("read:content-equal")
    reason = _bypass_reason(scope, (path_a, path_b))
    if reason is not None:
        scope.bypass("read_open", reason)
        return oracle(path_a, path_b)
    try:
        sheets_a = list_sheet_names(path_a)
        sheets_b = list_sheet_names(path_b)
    except Exception:  # noqa: BLE001 - 오라클과 같다: 예외면 False
        return False
    if sheets_a != sheets_b:
        return False                                         # 이름 목록이 다르면 호출 0
    names = sheets_a or [None]
    with _comparison([path_a, path_b], names, scope, 0, whole_book=True) as compare:
        for name in names:
            result = compare(name)
            if result is native.FALLBACK:
                break
            if not result and any(has_escaped_results(p, name) for p in (path_a, path_b)):
                break
            if not result or not same_uncached_formulas(path_a, path_b, name):
                return False
        else:
            return True
    with python_cache_misses():
        return oracle(path_a, path_b)


def changed_sheets(paths, names, scope, ref, sheet_changed):
    """시트 탭 워커의 판정: 바뀐 시트 이름 집합.

    paths: 쪽마다 경로("" = 그쪽 파일 없음 → 모든 시트가 []), ref: 기준 쪽 번호,
    sheet_changed(name) -> bool: 원래 시트 블록(예외면 True).
    값이 같아도 결과가 저장되지 않은 수식의 본문이 다르면 바뀐 시트다(폴더 비교와 같은 규칙).
    """
    names = list(names)

    def same_formulas(name):
        return all(same_uncached_formulas(paths[ref], p, name) for i, p in enumerate(paths) if i != ref)

    reason = _bypass_reason(scope, paths)
    if reason is not None:
        scope.bypass("read_open", reason)
        return {n for n in names if sheet_changed(n) or not same_formulas(n)}
    changed = set()
    with _comparison([p or None for p in paths], names, scope, ref, whole_book=False) as compare:
        for name in names:
            result = compare(name)
            if result is native.FALLBACK or not result and any(has_escaped_results(p, name) for p in paths):
                with python_cache_misses():
                    result = not sheet_changed(name)
            if not result or not same_formulas(name):
                changed.add(name)
    return changed
