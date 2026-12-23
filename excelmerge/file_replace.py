"""파일을 안전하게 바꾼다 — 저장(2파일 · 3파일)과 폴더 병합이 같이 쓴다.

대상 옆에 다 쓰고 확인한 임시 파일로 대상을 한 번에 바꾼다. 도중에 무엇이 실패해도 대상은 옛 내용이거나 완성된
새 내용이다. Windows 에서는 ReplaceFileW 를 써서 대상의 권한 · 숨김 속성 · 대체 스트림 · 만든 날짜가 남는다
(os.replace 는 임시 파일이 그 자리를 대신해 모두 초기화된다).
"""
import ctypes
import hashlib
import os
import shutil
import sys
import tempfile
import time
import uuid

from .logutil import log

_CHUNK = 1 << 20
_IGNORE_MERGE_ERRORS = 2         # 권한 · 속성을 옮길 권리가 없으면 옮기지 않고 바꾼다
_ACCESS_DENIED = 5
_NOT_FOUND = (2, 3)
# 잠깐 기다리면 풀리는 것 — 누가 읽는 중이거나(32 · 33 · 1224) 백신 등이 이름 바꾸기를 막았다(1175~1177)
_BUSY = frozenset({32, 33, 1224, 1175, 1176, 1177})


class FileChangedError(Exception):
    """비교한 뒤 외부에서 바뀐 파일이라 쓰지 않았다. path = 바뀐 파일."""

    def __init__(self, path: str):
        super().__init__(f"파일이 외부에서 변경되어 저장을 중단했습니다.\n{path}")
        self.path = path


def file_stat(path: str):
    """(수정 시각 ns, 크기) — 외부 변경 판정의 기준. 파일이 없으면 None."""
    try:
        st = os.stat(path)
        return (st.st_mtime_ns, st.st_size)
    except OSError:
        return None


def changed_file(expect):
    """expect = {경로: 비교할 때의 file_stat}. 지금 상태가 다른 첫 경로, 없으면 None."""
    return next((p for p, st in (expect or {}).items() if file_stat(p) != st), None)


def _side_path(path: str) -> str:
    """같은 폴더의 짧은 임시 이름 — 지원 확장자가 아니라 폴더 비교에 나오지 않는다."""
    while True:
        p = os.path.join(os.path.dirname(path), f"~em{uuid.uuid4().hex[:8]}.tmp")
        if not os.path.lexists(p):
            return p


def _remove(path: str, timeout: float = 1.0) -> None:
    end = time.monotonic() + timeout
    while True:
        try:
            return os.remove(path)
        except FileNotFoundError:
            return
        except OSError:
            if time.monotonic() >= end:
                log.warning("임시 파일을 지우지 못했습니다: %s", path, exc_info=True)
                return
            time.sleep(0.05)


def _replace_file_w(dst: str, src: str, backup: str) -> int:
    """ReplaceFileW → 0(성공) 또는 Windows 오류 번호."""
    fn = ctypes.WinDLL("kernel32", use_last_error=True).ReplaceFileW
    fn.argtypes = [ctypes.c_wchar_p] * 3 + [ctypes.c_uint32, ctypes.c_void_p, ctypes.c_void_p]
    fn.restype = ctypes.c_int
    if fn(dst, src, backup, _IGNORE_MERGE_ERRORS, None, None):
        return 0
    return ctypes.get_last_error() or 1


def _delete_denied(path: str) -> bool:
    """path 의 이름을 바꾸거나 지울 권한이 없는지(쓰기만 허용된 파일) — 없으면 파일을 바꿔 넣을 수 없다."""
    if sys.platform != "win32":
        return False
    k = ctypes.WinDLL("kernel32", use_last_error=True)
    k.CreateFileW.argtypes = [ctypes.c_wchar_p, ctypes.c_uint32, ctypes.c_uint32, ctypes.c_void_p,
                              ctypes.c_uint32, ctypes.c_uint32, ctypes.c_void_p]
    k.CreateFileW.restype = ctypes.c_void_p
    k.CloseHandle.argtypes = [ctypes.c_void_p]
    h = k.CreateFileW(path, 0x00010000, 7, None, 3, 0, None)      # DELETE · 모두 공유 · OPEN_EXISTING
    if h == ctypes.c_void_p(-1).value:
        return ctypes.get_last_error() == _ACCESS_DENIED
    k.CloseHandle(h)
    return False


def _swap_keeping(src: str, dst: str, expect=None) -> int:
    """대상의 권한 · 속성을 지키며 바꾼다 → 0 또는 오류 번호. 실패해도 대상은 그 자리에 있다.

    옛 파일을 옮겨 둘 이름을 직접 준다. 1177(옛 파일은 옮겼는데 새 파일을 못 옮김)이면 대상 자리가 비는데, 이름을
    주지 않으면 옛 파일이 어디로 갔는지 알 수 없다. 1175 · 1176 은 두 파일 모두 제자리에 있다.

    확인과 바꾸기 사이에 대상을 열고 있던 프로그램이 저장하고 닫을 수 있다 — 바꾸고 나서 옛 파일을 한 번 더 보고,
    기대한 것이 아니면 되돌려 놓고 FileChangedError 를 낸다."""
    old = _side_path(dst)
    err = _replace_file_w(dst, src, old)
    if err and not os.path.lexists(dst) and (os.path.lexists(old) or err not in _NOT_FOUND):
        if not _put_back(old, src, dst):
            return err                   # 옛 내용으로 되돌렸다
        err = 0
    if not err:
        if dst in (expect or {}) and os.path.lexists(old) and file_stat(old) != expect[dst]:
            _bring_back(old, dst)
            raise FileChangedError(dst)
        _remove(old)
    return err


def _bring_back(old: str, dst: str, timeout: float = 3.0) -> None:
    end = time.monotonic() + timeout
    while True:
        try:
            return os.replace(old, dst)
        except OSError as e:
            if time.monotonic() >= end:
                raise OSError("저장하는 동안 파일이 외부에서 변경되었습니다. 외부에서 변경된 파일은 다음 위치에 "
                              "보관되어 있습니다.\n" + old) from e
            time.sleep(0.05)


def _put_back(old: str, src: str, dst: str, timeout: float = 3.0) -> bool:
    """비어 있는 대상 자리를 채운다 → 새 내용이면 True, 옛 내용이면 False."""
    end = time.monotonic() + timeout
    while True:
        for path, new in ((old, False), (src, True)):
            try:
                os.rename(path, dst)
                return new
            except OSError:
                if os.path.lexists(dst):         # 그 사이 다른 프로그램이 만들었다 — 그것이 대상이다
                    _remove(old)
                    return False
        if time.monotonic() >= end:
            break
        time.sleep(0.05)
    try:
        _write_new(old, dst)                     # 이름은 못 바꿔도 읽을 수는 있다
        os.utime(dst, ns=(os.stat(old).st_atime_ns, os.stat(old).st_mtime_ns))
        _remove(old)
        return False
    except OSError as e:
        raise OSError("파일을 저장하지 못했습니다. 원래 파일은 다음 위치에 보관되어 있습니다.\n"
                      + old) from e


def replace_file(src: str, dst: str, timeout: float = 3.0, *, expect=None):
    """다 쓴 임시 파일로 원본을 바꾼다 → 바꾼 뒤의 file_stat. Windows 는 누가 원본을 **읽는 중이면** 바꾸지 못한다 —
    시트 탭 색칠처럼 뒤에서 읽던 것이 끝나길 잠깐 기다린다. 계속 막혀 있으면 오류를 낸다.

    expect = {경로: file_stat} 을 주면 바꾸기 직전마다(기다린 뒤에도) 확인하고, 다르면 바꾸지 않고
    FileChangedError 를 낸다."""
    end = time.monotonic() + timeout
    denied = 0
    while True:
        changed = changed_file(expect)
        if changed is not None:
            raise FileChangedError(changed)
        late = time.monotonic() >= end
        err = 0
        if sys.platform == "win32" and os.path.isfile(dst) and not os.path.islink(dst):
            err = _swap_keeping(src, dst, expect)
            if not err:
                return file_stat(dst)
            denied += err == _ACCESS_DENIED
            late = late or denied > 5            # 사용 중(32)이 아니라 권한 문제다 — 기다려도 풀리지 않는다
        # 막힌 것이 풀리길 기다린다. 그 밖(지원하지 않는 파일 시스템 등)은 바로, 끝내 안 되면 마지막에 os.replace 로.
        if late or not (err in _BUSY or 0 < denied < 3 and err == _ACCESS_DENIED):
            try:
                os.replace(src, dst)
                return file_stat(dst)
            except PermissionError as e:
                if late:
                    if err in (32, 33):          # os.replace 는 '액세스 거부' 로만 알린다
                        raise ctypes.WinError(err) from None
                    raise e
        time.sleep(0.05)


# ── 복사로 덮어쓰기(폴더 병합) ───────────────────────────────────────────────

def _digest(path: str) -> bytes:
    with open(path, "rb") as f:
        return hashlib.file_digest(f, "blake2b").digest()


def _write_new(src: str, dst: str) -> None:
    """src 의 내용으로 **없던** 파일 dst 를 만든다. 되읽어 전부 같은지 확인하고, 실패하면 dst 를 남기지 않는다."""
    before = file_stat(src)
    h = hashlib.blake2b()
    with open(src, "rb") as fi:
        fo = open(dst, "xb")
        try:
            with fo:
                while chunk := fi.read(_CHUNK):
                    h.update(chunk)
                    fo.write(chunk)
            if file_stat(src) != before:
                raise OSError("복사하는 동안 원본 파일이 변경되었습니다.")
            if _digest(dst) != h.digest():
                raise OSError("복사한 내용이 원본 파일과 다릅니다.")
        except BaseException:
            _remove(dst)
            raise


def _write_over(src: str, dst: str) -> None:
    with open(src, "rb") as fi, open(dst, "r+b") as fo:
        size = os.fstat(fi.fileno()).st_size
        if os.fstat(fo.fileno()).st_size < size:
            fo.truncate(size)                    # 공간이 모자라면 옛 내용을 덮기 전에 멈춘다
        shutil.copyfileobj(fi, fo, _CHUNK)
        fo.truncate(size)


def _overwrite_in_place(src: str, dst: str) -> None:
    """폴더에 파일을 만들거나 바꿀 권한은 없고 dst 에 쓸 수만 있을 때 — 새 내용과 옛 내용을 임시 폴더에 다 떠 둔
    뒤에 쓰고, 도중에 실패하면 옛 내용을 되돌린다."""
    keep = tempfile.mkdtemp(prefix="em_copy_")
    try:
        new, old = os.path.join(keep, "new"), os.path.join(keep, "old")
        _write_new(src, new)
        _write_new(dst, old)
        try:
            _write_over(new, dst)
            if _digest(dst) != _digest(new):
                raise OSError("복사한 내용이 원본 파일과 다릅니다.")
        except BaseException:
            try:
                _write_over(old, dst)
            except OSError as e:
                saved, keep = old, ""
                raise OSError("파일을 복사하지 못했습니다. 원래 파일은 다음 위치에 보관되어 있습니다.\n"
                              + saved) from e
            raise
    finally:
        if keep:
            shutil.rmtree(keep, ignore_errors=True)


def copy_over(src: str, dst: str) -> None:
    """src 의 **내용만** dst 에 복사한다(속성 · 수정 시각은 가져오지 않는다). 실패하면 dst 는 그대로다.

    dst 가 읽기 전용이거나 다른 프로그램이 쓰기를 막고 있으면 아무것도 하지 않고 오류를 낸다."""
    if os.path.islink(dst):
        dst = os.path.realpath(dst)              # 링크가 아니라 가리키는 파일을 바꾼다
    exists = os.path.lexists(dst)
    if exists:
        if os.path.samefile(src, dst):
            raise shutil.SameFileError(f"원본과 대상이 같은 파일입니다: {dst}")
        with open(dst, "r+b"):
            pass
        if _delete_denied(dst):
            return _overwrite_in_place(src, dst)
    tmp = _side_path(dst)
    try:
        _write_new(src, tmp)
        replace_file(tmp, dst)
    except OSError as e:
        if exists and (e.filename == tmp and not os.path.lexists(tmp)
                       or os.path.lexists(tmp) and getattr(e, "winerror", None) == _ACCESS_DENIED):
            # 폴더에 파일을 만들거나 dst 를 바꿀 권한은 없다
            return _overwrite_in_place(src, dst)
        if e.filename == tmp:
            e.filename = dst                     # 사용자가 아는 이름으로 알린다
        raise
    finally:
        if os.path.lexists(tmp):
            _remove(tmp)
