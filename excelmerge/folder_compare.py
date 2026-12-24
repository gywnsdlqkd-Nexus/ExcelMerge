"""폴더 단위 비교 백엔드 — 순수 로직(UI 비의존).

두 폴더를 재귀 순회해 지원 확장자(SUPPORTED_EXTS) 파일을 상대경로로 매칭하고,
각 파일 쌍을 same/values_same/modified/only_a/only_b 로 분류한다.

동일/변경 판정은 **바이트 해시**를 먼저 쓴다(크기 우선 비교 후 같으면 청크 단위 SHA1).
바이트가 같으면 즉시 SAME(가장 빠른 경로). 바이트가 다르면 지원 형식(xlsx/json/uasset)에
한해 **내용 비교**로 재확인한다 — xlsx 재저장(메타데이터·수식 캐시·스타일만 바뀜)처럼
논리적으로 동일한데 바이트만 다른 파일을 SAME으로 바로잡기 위함(v165~).
내용 비교는 바이트가 다른 소수 파일에만 수행되므로 대부분 파일은 빠른 바이트 경로를 탄다.
값이 같으면 이어서 수식 · 값 종류 · 매크로를 확인하고, 다르면 SAME 이 아니라 VALUES_SAME 으로 둔다.
"""
import os
import threading
from concurrent.futures import ThreadPoolExecutor

from .logutil import log

from .loaders import (
    SUPPORTED_EXTS, EXCEL_EXTS, align_tables, load_values_any, list_sheet_names,
    same_uncached_formulas, text_damage,
)
from . import file_errors, native, native_read, value_notes

# 상태 상수 — 뷰/테마가 색 매핑에 사용.
SAME = "same"
VALUES_SAME = "values_same"      # 값은 같고 수식 · 값 종류 · 매크로가 다르다(값 외 차이)
MODIFIED = "modified"
ONLY_A = "only_a"
ONLY_B = "only_b"

_CHUNK = 1 << 20   # 1 MiB — 바이트 비교 청크
# 매칭 파일쌍 동일성 판정 병렬도. SHA·calamine 모두 GIL을 풀어 실제 병렬 이득.
_CMP_WORKERS = min(8, (os.cpu_count() or 2))

# 파일쌍 동일성 판정 캐시 — (경로,mtime,size)×2 키. 파일이 바뀌면 키가 달라져 자동 무효화되므로
# 새로고침·병합 직후 재스캔에서 안 바뀐 파일은 재해시/재로드를 건너뛴다. dict get/set는 GIL 하
# 원자적이라 스레드 풀에서 락 없이 안전(동일 키 중복 계산은 같은 값이라 무해).
_pair_equal_cache: dict = {}
_pair_notes_cache: dict = {}     # 값이 같은 쌍의 값 외 차이 이름들 — 같은 키
# 값 외 차이는 한 쌍씩 확인한다 — 파이썬으로 훑어 함께 돌려도 빨라지지 않고, 큰 시트를 여럿 펼치면 메모리만 늘어난다.
_one_pair = threading.Lock()
_CACHE_CAP = 20000   # 무한 증식 방지 상한 — 초과 시 전체 비움


class FolderEntry:
    """폴더 비교 결과의 한 파일 항목.

    rel_path : 폴더 기준 상대경로(표시·매칭용, 항상 '/' 구분자).
    path_a   : A 폴더 내 절대경로(없으면 "").
    path_b   : B 폴더 내 절대경로(없으면 "").
    status   : SAME | VALUES_SAME | MODIFIED | ONLY_A | ONLY_B.
    """
    __slots__ = ("rel_path", "path_a", "path_b", "status", "error", "notes")

    def __init__(self, rel_path: str, path_a: str, path_b: str, status: str):
        self.rel_path = rel_path
        self.path_a = path_a
        self.path_b = path_b
        self.status = status
        self.error = ""          # 읽지 못한 파일과 이유(있으면 status 는 MODIFIED)
        self.notes = ()          # 값은 같은데 다른 점의 이름들(value_notes.file_differences)

    @property
    def name(self) -> str:
        return self.rel_path.rsplit("/", 1)[-1]

    def __repr__(self):
        return f"FolderEntry({self.rel_path!r}, {self.status})"


def _is_supported(name: str) -> bool:
    return os.path.splitext(name)[1].lower() in SUPPORTED_EXTS


def scan_folder(root: str, unread: list = None) -> dict:
    """root 이하를 재귀 순회하며 지원 확장자 파일을 수집한다.

    반환: {rel_key: (rel_display, abs_path)}
      rel_key     — 매칭용 정규화 키(소문자, '/' 구분자). 대소문자 무시 매칭.
      rel_display — 표시용 상대경로(원본 대소문자 유지, '/' 구분자).
    """
    result: dict = {}
    if not root or not os.path.isdir(root):
        return result
    root = os.path.abspath(root)
    onerror = None if unread is None else unread.append      # 열지 못한 하위 폴더(OSError)
    for dirpath, _dirnames, filenames in os.walk(root, onerror=onerror):
        for fn in filenames:
            if not _is_supported(fn):
                continue
            abs_path = os.path.join(dirpath, fn)
            rel = os.path.relpath(abs_path, root).replace(os.sep, "/")
            result[rel.lower()] = (rel, abs_path)
    return result


def files_equal(path_a: str, path_b: str, failed: list = None) -> bool:
    """두 파일이 바이트 단위로 동일한지. 크기가 다르면 즉시 False.
    청크 단위 스트리밍 비교로 **첫 불일치에서 즉시 중단**한다(구현: 해시 대신 직접 비교 —
    다른 파일을 끝까지 읽지 않아 빠름). 오류(권한/삭제 등)는 보수적으로 False(=변경 취급)이고 failed 에
    (경로, 예외)로 남긴다."""
    try:
        if os.path.getsize(path_a) != os.path.getsize(path_b):
            return False
        with open(path_a, "rb") as fa, open(path_b, "rb") as fb:
            while True:
                ca = fa.read(_CHUNK)
                cb = fb.read(_CHUNK)
                if ca != cb:
                    return False
                if not ca:      # 둘 다 EOF (크기 동일 보장) → 완전 일치
                    return True
    except OSError as e:
        if failed is not None:
            failed.append((path_b if e.filename == path_b else path_a, e))
        return False


def content_equal(path_a: str, path_b: str, *, native_scope=None, failed: list = None) -> bool:
    """지원 형식(xlsx/json/uasset)의 '논리적 내용'이 같은지 — _content_equal_py 와 같은 답.

    xlsx/xlsm 쌍은 네이티브 판정(읽기 설계 v2 6장)을 먼저 해 보고, 거절되면 원래 함수
    (_content_equal_py)가 파이썬 전용 읽기 문맥에서 처음부터 다시 판정한다.
    읽지 못해 거짓이면 failed 에 (경로, 예외)를 남긴다."""
    failed = [] if failed is None else failed
    same = native_read.content_equal(path_a, path_b, lambda a, b: _content_equal_py(a, b, failed), native_scope)
    if not same and not failed:
        for path in (path_a, path_b):
            # 열지 못한 통합 문서는 시트 이름 목록이 비어 '시트가 다름' 으로 끝난다
            if os.path.splitext(path)[1].lower() in EXCEL_EXTS and not list_sheet_names(path):
                try:
                    load_values_any(path)
                except Exception as e:
                    failed.append((path, e))
    return same


def _content_equal_py(path_a: str, path_b: str, failed: list = None) -> bool:
    """지원 형식(xlsx/json/uasset)의 '논리적 내용'이 같은지 — 바이트가 다를 때만 쓰는 보정.
    - xlsx 계열: 시트 이름 목록이 같고, 각 시트의 계산값 매트릭스가 모두 같으면 True.
      계산 결과가 저장되지 않은 수식은 값으로 비교할 수 없어 수식 본문까지 같아야 한다.
    - json: 같은 항목을 표로 맞춘 매트릭스(표 밖의 항목 포함)와 표 항목의 이름이 모두 같으면 True.
    - csv/tsv: 구분자를 맞춘 매트릭스와 구분자가 모두 같으면 True. uasset: 매트릭스가 같으면 True.
    - 글자 파일에 손상된 바이트가 있으면 그 값까지 같아야 True.
    로드 실패/미지원 확장자는 False(=바이트 판정 유지 → modified)."""
    ext = os.path.splitext(path_a)[1].lower()
    reading = path_a

    def load(path, *args):
        nonlocal reading
        reading = path
        return load_values_any(path, *args)
    try:
        if ext in EXCEL_EXTS:
            sheets_a = list_sheet_names(path_a)
            sheets_b = list_sheet_names(path_b)
            if sheets_a != sheets_b:
                return False
            for sh in (sheets_a or [None]):   # 시트명 취득 실패 시 첫 시트만
                if (load(path_a, None, sh) != load(path_b, None, sh)
                        or not same_uncached_formulas(path_a, path_b, sh)):
                    return False
            return True
        if ext in (".json", ".uasset", ".csv", ".tsv"):
            a, b = load(path_a), load(path_b)
            a, b = align_tables((path_a, path_b), (a, b))
            if any(getattr(a, k, None) != getattr(b, k, None) for k in ("section", "delim")):
                return False                 # 표 항목이나 구분자가 다르면 셀이 같아도 다른 파일이다
            return a == b and text_damage(path_a) == text_damage(path_b)
    except Exception as e:
        if failed is not None:
            failed.append((reading, e))
        return False
    return False


def _cache_key(path_a: str, path_b: str):
    """(경로,mtime,size)×2 캐시 키. stat 실패면 None(=캐시 우회)."""
    try:
        sa, sb = os.stat(path_a), os.stat(path_b)
        return (path_a, sa.st_mtime, sa.st_size, path_b, sb.st_mtime, sb.st_size)
    except OSError:
        return None


def _cache_put(key, value, cache=_pair_equal_cache):
    if key is not None:
        if len(cache) > _CACHE_CAP:
            cache.clear()
        cache[key] = value
    return value


def _pair_notes(path_a: str, path_b: str, stop=lambda: False) -> tuple:
    """바이트는 다르고 값이 같은 쌍의 값 외 차이. 확인하지 못하면 다르다고 하지 않는다."""
    key = _cache_key(path_a, path_b)
    if key in _pair_notes_cache:
        return _pair_notes_cache[key]
    while not _one_pair.acquire(timeout=0.1):
        if stop():
            return ()
    try:
        if key in _pair_notes_cache:                 # 기다리는 동안 다른 스캔이 같은 쌍을 확인했다
            return _pair_notes_cache[key]
        notes = value_notes.file_differences(path_a, path_b, value_notes.taking_turns(stop))
        return _cache_put(key, notes, _pair_notes_cache)
    except value_notes.Stopped:
        return ()
    except Exception:
        log.warning("값 외 차이를 확인하지 못했습니다: %s", path_a, exc_info=True)
        return ()
    finally:
        _one_pair.release()


def _pair_same(path_a: str, path_b: str, *, native_scope=None) -> tuple:
    """(파일쌍이 논리적으로 동일한가, 읽지 못한 이유) — (경로,mtime,size) 캐시 경유.
    바이트가 같으면 SAME, 다르면 내용 비교로 재확인(재저장 오탐 보정). stat 실패 시 캐시 우회."""
    key = _cache_key(path_a, path_b)
    if key is not None and _pair_equal_cache.get(key) is not None:
        return _pair_equal_cache[key], ""
    failed: list = []
    if files_equal(path_a, path_b, failed):
        _cache_put(key, (), _pair_notes_cache)       # 바이트까지 같으면 값 외 차이도 없다
        return _cache_put(key, True), ""
    if failed:
        return False, _unread(path_a, *failed[0])
    return _same_content(path_a, path_b, native_scope)


def _same_content(path_a: str, path_b: str, native_scope) -> tuple:
    """바이트가 다른 쌍의 (값이 같은가, 읽지 못한 이유) — _pair_same 과 같은 캐시. 읽지 못한 답은 기억하지 않는다."""
    key = _cache_key(path_a, path_b)
    if key is not None and _pair_equal_cache.get(key) is not None:
        return _pair_equal_cache[key], ""
    failed: list = []
    try:
        same = content_equal(path_a, path_b, native_scope=native_scope, failed=failed)
    except native.NativeRequiredError:
        raise                          # 모드 1 · strict 의 실패는 False 로 바꾸지 않는다
    except Exception as e:
        log.warning("내용을 비교하지 못했습니다: %s", path_a, exc_info=True)
        same, failed = False, [("", e)]
    error = _unread(path_a, *failed[0]) if failed and not same else ""
    return (False, error) if error else (_cache_put(key, same), "")


def _unread(path_a: str, path: str, exc) -> str:
    """읽지 못한 파일과 이유를 담은 문장. 이유를 모르면 "" — 표가 아닌 uasset 처럼 값으로 비교할 수 없는 파일도 있다."""
    cause, todo = file_errors.read_reason(exc, path)
    if not cause and not todo and isinstance(exc, OSError):
        cause = str(exc)
    side = "A" if path == path_a else "B"
    return f"{side} 파일을 읽지 못해 변경으로 표시합니다. {cause or todo}" if cause or todo else ""


def compare_folders(root_a: str, root_b: str, progress=None, deep: bool = True, *,
                    native_scope=None, unread: list = None) -> list:
    """A/B 폴더를 비교해 FolderEntry 리스트를 rel_path 정렬 순으로 반환한다.

    한쪽 root가 비어 있으면(폴더 미지정) 반대쪽 파일만 only_* 로 나열한다.

    양쪽에 있는 파일쌍의 동일성 판정(바이트 비교 + 내용 비교)은 스레드 풀로 병렬화하며
    (경로,mtime,size) 캐시로 반복 스캔의 재계산을 피한다. 결과 순서는 최종 조립에서 rel_path
    정렬로 결정론적으로 유지된다.
    progress(done, total) 콜백이 주어지면 파일쌍 판정 진행 상황을 보고한다(소비 스레드 1곳에서만 호출).

    deep=False 면 **바이트 비교까지만** 하고 즉시 반환한다(전체 폴더 353쌍 기준 7.5초 → 0.6초).
    바이트가 다른 쌍은 일단 MODIFIED 로 두고, 값까지 같은 재저장 오탐은 refine_modified 가
    뒤에서 정정한다 — 목록을 먼저 띄우고 정밀 판정을 백그라운드로 미루기 위한 2단계 경로."""
    # deep 판정의 네이티브 집계 단위(읽기 설계 v2 8.2): 넘겨받지 않았으면 이 호출이 주인이다.
    own_scope = deep and native_scope is None
    if own_scope:
        native_scope = native.Scope("read:folder-deep")
    try:
        return _compare_folders(root_a, root_b, progress, deep, native_scope, unread)
    finally:
        if own_scope:
            log.info(native_scope.finish())


def _compare_folders(root_a, root_b, progress, deep, native_scope, unread=None):
    a_map, b_map = scan_folder(root_a, denied_a := []), scan_folder(root_b, denied_b := [])
    # 한쪽에서 열지 못한 폴더 아래는 양쪽에서 모두 뺀다 — 두면 반대쪽 파일이 '한쪽에만 있음' 이 된다
    for side, root, denied in (("A", root_a, denied_a), ("B", root_b, denied_b)):
        for exc in denied:
            rel = os.path.relpath(exc.filename, os.path.abspath(root)).replace(os.sep, "/")
            if unread is not None:
                unread.append(f"{rel}({side})")
            for files in (a_map, b_map):
                for key in [k for k in files if rel == "." or k.startswith(rel.lower() + "/")]:
                    del files[key]

    keys = sorted(set(a_map) | set(b_map))
    matched = [k for k in keys if k in a_map and k in b_map]

    def _classify(key):
        pa, pb = a_map[key][1], b_map[key][1]
        # deep=False: 바이트 비교까지만(빠름). 재저장 오탐 보정은 refine_modified 가 뒤에서 한다.
        if deep:
            same, errors[key] = _pair_same(pa, pb, native_scope=native_scope)
        else:
            failed: list = []
            same = files_equal(pa, pb, failed)
            errors[key] = _unread(pa, *failed[0]) if failed else ""
        if same and deep:
            notes[key] = _pair_notes(pa, pb)
        return key, MODIFIED if not same else VALUES_SAME if notes.get(key) else SAME

    status_map: dict = {}
    errors: dict = {}
    notes: dict = {}
    if matched:
        total = len(matched)
        done = 0
        with ThreadPoolExecutor(max_workers=_CMP_WORKERS) as ex:
            for key, status in ex.map(_classify, matched):
                status_map[key] = status
                done += 1
                if progress is not None:
                    progress(done, total)

    entries: list = []
    for key in keys:
        a = a_map.get(key)
        b = b_map.get(key)
        if a and b:
            entries.append(FolderEntry(a[0], a[1], b[1], status_map[key]))
            entries[-1].error = errors.get(key, "")
            entries[-1].notes = notes.get(key, ())
        elif a:
            entries.append(FolderEntry(a[0], a[1], "", ONLY_A))
        else:
            entries.append(FolderEntry(b[0], "", b[1], ONLY_B))
    return entries


def refine_modified(entries: list, progress=None, *, native_scope=None, stop=lambda: False) -> list:
    """1차(바이트) 판정에서 MODIFIED 로 남은 쌍을 내용 비교로 재확인한다.

    반환: **실제로는 값이 같아 SAME 으로 정정해야 할** entries 인덱스 리스트. 그 쌍들의 값 외 차이는 오래 걸려
    pair_differences 가 이어서 확인한다. 읽지 못한 쌍은 entry.error 에 이유를 남긴다. stop() 이 참이면 남은 쌍은 보지 않는다.
    정정 방향이 MODIFIED→SAME 뿐이라(넓게 잡은 것을 좁히는 방향) 정정 전 목록으로
    작업해도 위험하지 않다 — 같은 파일을 병합해도 내용이 같아 무해하다.

    깊은 판정 결과는 _pair_same 과 같은 캐시에 넣어, 다음 스캔(deep=True 포함)이 즉시 끝나게 한다."""
    targets = [(i, e.path_a, e.path_b) for i, e in enumerate(entries)
               if e.status == MODIFIED and e.path_a and e.path_b and not e.error]
    if not targets:
        return []

    def _check(item):
        i, pa, pb = item
        # 바이트는 이미 다름이 확정 → 내용만 보면 된다
        return i, *((False, "") if stop() else _same_content(pa, pb, native_scope))

    fixed = []
    total = len(targets)
    done = 0
    with ThreadPoolExecutor(max_workers=_CMP_WORKERS) as ex:
        for i, same, error in ex.map(_check, targets):
            if same:
                fixed.append(i)
            elif error:
                entries[i].error = error
            done += 1
            if progress is not None:
                progress(done, total)
    return fixed


def pair_differences(entries: list, indices: list, progress=lambda _done, _total: None, stop=lambda: False):
    """값이 같은 쌍들(refine_modified 의 반환)의 값 외 차이를 (인덱스, 이름들)로 하나씩 낸다. 다른 점이 없으면 내지 않는다."""
    for n, i in enumerate(indices):
        if stop():
            return
        progress(n, len(indices))
        notes = _pair_notes(entries[i].path_a, entries[i].path_b, stop)
        if notes:
            yield i, notes
    progress(len(indices), len(indices))


def summarize(entries: list) -> dict:
    """상태별 개수 요약 — 상태바/툴팁 표시용."""
    counts = {SAME: 0, VALUES_SAME: 0, MODIFIED: 0, ONLY_A: 0, ONLY_B: 0}
    for e in entries:
        counts[e.status] = counts.get(e.status, 0) + 1
    return counts
