"""파일을 안전하게 바꾼다 — 저장(2파일 · 3파일)과 폴더 병합이 같이 쓴다.

대상 옆에 다 쓰고 확인한 임시 파일로 대상을 한 번에 바꾼다. 도중에 무엇이 실패해도 대상은 옛 내용이거나 완성된
새 내용이다. Windows 에서는 ReplaceFileW 를 써서 대상의 권한 · 숨김 속성 · 대체 스트림 · 만든 날짜가 남는다
(os.replace 는 임시 파일이 그 자리를 대신해 모두 초기화된다). ReplaceFileW 는 옛 파일을 치운 뒤 새 파일을 놓아 대상이
잠깐 없어지므로, 대상의 다른 이름(하드 링크)에 대고 쓴 뒤 os.replace 로 한 번에 바꾼다(_swap_linked).
"""
import ctypes
import hashlib
import os
import shutil
import stat
import struct
import sys
import tempfile
import threading
import time
import uuid

from .logutil import log

_CHUNK = 1 << 20
_IGNORE_MERGE_ERRORS = 2         # 권한 · 속성을 옮길 권리가 없으면 옮기지 않고 바꾼다
_ACCESS_DENIED = 5
_NOT_FOUND = (2, 3)
_DENIED_WAIT = 1.0
_IN_USE = (32, 33, 1224)         # 누가 읽는 중이다 — 기다리면 풀린다
# 그 밖에 잠깐 다시 해 볼 것과 횟수. 넘으면 os.replace 로 해 본다 — 이름 바꾸기가 막힌 것(1175~1177)은 백신 등이
# 잠깐 잡은 것일 수도 있지만, ReplaceFileW 를 늘 이렇게 거절하는 파일 서버도 있다(파일마다 3초를 기다리지 않게).
_RETRIES = {_ACCESS_DENIED: 3, 1175: 10, 1176: 10, 1177: 10}


class FileChangedError(Exception):
    """비교한 뒤 외부에서 바뀐 파일이라 쓰지 않았다. path = 바뀐 파일."""
    explained = True                 # 문구를 그대로 보인다(file_errors.explained)

    def __init__(self, path: str):
        super().__init__(f"파일이 외부에서 변경되어 저장을 중단했습니다.\n{path}")
        self.path = path


class OriginalMovedError(OSError):
    """원래 파일이 다른 이름으로 남아 있다 — 문구에 그 위치가 있으므로 화면에 그대로 보여야 한다."""
    explained = True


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


def changed_by(error, expect):
    """저장이 error 로 멈춘 원인이 외부 변경이면 바뀐 파일, 아니면 None."""
    if isinstance(error, FileChangedError):
        return error.path
    # 원래 파일을 옮겨 둔 채 끝났으면 상태가 다른 것은 당연하다 — '외부에서 변경' 으로 알리면 위치를 잃는다
    return None if isinstance(error, OriginalMovedError) else changed_file(expect)


def temp_beside(path: str, ext: str = ".tmp") -> str:
    """같은 폴더의 짧은 임시 이름 — 지원 확장자가 아니라 폴더 비교에 나오지 않는다. 부를 때마다 다르다: 두 탭이 한 파일을 함께
    저장할 때 이름이 같으면 서로의 내용을 덮어, 저장했다고 알린 값이 파일에 없었다."""
    while True:
        p = os.path.join(os.path.dirname(path), f"~em{uuid.uuid4().hex[:8]}{ext}")
        if not os.path.lexists(p):
            return p


_side_path = temp_beside


def _remove(path: str, timeout: float = 1.0) -> None:
    end = time.monotonic() + timeout
    while True:
        try:
            return os.remove(path)
        except FileNotFoundError:
            return
        except OSError:
            # 저장하는 사이 대상이 읽기 전용이 되면 그 하드 링크도 그렇다. 속성을 풀면 대상까지 풀리므로 그대로 지운다.
            # FileDispositionInfoEx: DELETE | POSIX_SEMANTICS | IGNORE_READONLY_ATTRIBUTE
            if sys.platform == "win32" and not _set_info(path, 21, struct.pack("<I", 0x13)):
                return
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
    return sys.platform == "win32" and _open_to_delete(path) == _ACCESS_DENIED


def _temp_unusable(path: str) -> bool:
    """임시 파일 path 를 만들어 이름을 바꿀 수 없는 폴더인지 — 만들 수만 있고 지울 수 없는 폴더에 임시 파일을 두면
    이름도 못 바꾸고 지우지도 못한다. 닫으면 저절로 지워지는 빈 파일로 본다."""
    return sys.platform == "win32" and bool(_open_to_delete(path, probe=True))


def _open_to_delete(path: str, probe: bool = False) -> int:
    """지울 권한으로 열어 본다 → 0 또는 Windows 오류 번호. probe 면 path 를 새로 만들어 보고 지운다."""
    k = ctypes.WinDLL("kernel32", use_last_error=True)
    k.CreateFileW.argtypes = [ctypes.c_wchar_p, ctypes.c_uint32, ctypes.c_uint32, ctypes.c_void_p,
                              ctypes.c_uint32, ctypes.c_uint32, ctypes.c_void_p]
    k.CreateFileW.restype = ctypes.c_void_p
    k.CloseHandle.argtypes = [ctypes.c_void_p]
    # DELETE · 모두 공유 · CREATE_NEW 또는 OPEN_EXISTING · FILE_FLAG_DELETE_ON_CLOSE
    h = k.CreateFileW(path, 0x00010000, 7, None, 1 if probe else 3, 0x04000000 if probe else 0, None)
    if h == ctypes.c_void_p(-1).value:
        return ctypes.get_last_error() or 1
    try:
        return _open_to_delete(path) if probe else 0
    finally:
        k.CloseHandle(h)


def _swap_linked(src: str, dst: str, expect, end: float):
    """대상이 한순간도 없어지지 않게, 권한 · 속성을 지키며 바꾼다 → 0 또는 '사용 중' 오류 번호. 이 방법을 쓸 수 없는
    곳(하드 링크를 지원하지 않는 위치 등)이면 None. 실패하면 src 와 dst 는 처음 그대로다.

    대상에 link 라는 이름을 하나 더 붙이고 그것을 ReplaceFileW 로 바꾼다 — 권한 · 속성이 옮겨진 새 파일이 link 에,
    옛 파일(대상과 같은 파일)이 old 에 놓인다. 그 link 로 대상을 한 번에 바꾼다. old 로는 바꾸기 직전에 대상을 연
    프로그램이 저장했는지 본다. 읽기 전용이거나 지울 권한이 없는 대상은 link 도 지울 수 없어 시작하지 않는다."""
    try:
        if os.stat(dst).st_file_attributes & stat.FILE_ATTRIBUTE_READONLY or _delete_denied(dst):
            return None
        link, old = _side_path(dst), _side_path(dst)
        os.link(dst, link)
    except OSError:
        return None
    try:
        err = _replace_file_w(link, src, old)
        if err:
            return err if err in _IN_USE else None
        try:
            denied = None
            while True:
                changed = changed_file(expect)
                if changed is not None:
                    raise FileChangedError(changed)
                err = _open_for_writing(dst) or _rename_over(link, dst)
                if err == _ACCESS_DENIED:
                    # 파일 서버에서는 누가 잠깐 조회만 해도 거절된다. 계속 거절되면 삭제를 허용하고 열어 둔 파일도
                    # 바꿀 수 있는 방법을 쓴다 — 그때만 대상이 아주 잠깐 없어진다.
                    now = time.monotonic()
                    denied = denied or now
                    if now >= min(end, denied + _DENIED_WAIT):
                        err = _swap_keeping(link, dst, expect)
                if not err:
                    break
                if time.monotonic() >= end:
                    if not _give_back(link, src):
                        raise PermissionError(13, ctypes.FormatError(32), dst, 32)
                    return 32 if err == _ACCESS_DENIED else err
                time.sleep(0.05)                 # 누가 대상이나 방금 만든 link 를 잠깐 열었다
        except BaseException as e:
            _give_back(link, src)
            if isinstance(e, OSError) and e.filename == link:
                e.filename = src                 # 부른 쪽이 아는 이름으로 알린다
            raise
        if dst in (expect or {}) and os.path.lexists(old) and file_stat(old) != expect[dst]:
            keep, old = old, link                # 되돌리지 못하면 외부에서 저장한 내용은 여기에만 있다
            _bring_back(keep, dst)
            raise FileChangedError(dst)
        return 0
    finally:
        for p in (link, old):
            if os.path.lexists(p):
                _remove(p)


def _give_back(link: str, src: str, timeout: float = 1.0) -> bool:
    """새 내용을 원래 임시 이름으로 돌려 다시 쓸 수 있게 한다."""
    end = time.monotonic() + timeout
    while os.path.lexists(link):
        try:
            os.replace(link, src)
        except OSError:
            if time.monotonic() >= end:
                return False
            time.sleep(0.05)
    return os.path.lexists(src)


def _rename_over(src: str, dst: str) -> int:
    """src 의 이름을 dst 로 바꿔 dst 를 한 번에 대신한다 → 0 또는 '사용 중' · '액세스 거부' 오류 번호.

    os.replace 는 누가 삭제를 허용하고 연 파일(백신 · 다른 비교 창)도 바꾸지 못한다. POSIX 방식은 바꿀 수 있고, 지원하지
    않는 위치에서만 os.replace 를 쓴다."""
    err = _set_info(src, 22, struct.pack("<IIQI", 3, 0, 0, len(n := os.path.abspath(dst).encode("utf-16-le"))) + n + b"\0\0")
    if not err or err in _IN_USE:                # FileRenameInfoEx: REPLACE_IF_EXISTS | POSIX_SEMANTICS
        return err
    try:
        os.replace(src, dst)
        return 0
    except PermissionError:
        return _ACCESS_DENIED


def _open_for_writing(path: str) -> int:
    """누가 path 에 쓰려고 열어 두었으면 '사용 중' 오류 번호, 아니면 0. 삭제를 허용하고 열어 둔 파일은 바꿀 수 있지만,
    쓰는 중이었다면 그 뒤에 쓰는 내용이 이름 없는 옛 파일로 가서 사라진다."""
    err = _try_open(path, 0x80000000, 5)         # GENERIC_READ, 읽기와 삭제만 같이 허용
    return err if err in _IN_USE else 0


def _try_open(path: str, access: int, share: int) -> int:
    k = ctypes.WinDLL("kernel32", use_last_error=True)
    k.CreateFileW.argtypes = [ctypes.c_wchar_p, ctypes.c_uint32, ctypes.c_uint32, ctypes.c_void_p,
                              ctypes.c_uint32, ctypes.c_uint32, ctypes.c_void_p]
    k.CreateFileW.restype = ctypes.c_void_p
    k.CloseHandle.argtypes = [ctypes.c_void_p]
    h = k.CreateFileW(path, access, share, None, 3, 0, None)
    if h == ctypes.c_void_p(-1).value:
        return ctypes.get_last_error() or 1
    k.CloseHandle(h)
    return 0


def _set_info(path: str, kind: int, data: bytes) -> int:
    """SetFileInformationByHandle → 0 또는 Windows 오류 번호."""
    k = ctypes.WinDLL("kernel32", use_last_error=True)
    k.CreateFileW.argtypes = [ctypes.c_wchar_p, ctypes.c_uint32, ctypes.c_uint32, ctypes.c_void_p,
                              ctypes.c_uint32, ctypes.c_uint32, ctypes.c_void_p]
    k.CreateFileW.restype = ctypes.c_void_p
    k.CloseHandle.argtypes = [ctypes.c_void_p]
    k.SetFileInformationByHandle.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.c_char_p, ctypes.c_uint32]
    h = k.CreateFileW(path, 0x00110000, 7, None, 3, 0x00200000, None)     # DELETE | SYNCHRONIZE · 링크 자체
    if h == ctypes.c_void_p(-1).value:
        return ctypes.get_last_error() or 1
    try:
        return 0 if k.SetFileInformationByHandle(h, kind, data, len(data)) else ctypes.get_last_error() or 1
    finally:
        k.CloseHandle(h)


def _swap_keeping(src: str, dst: str, expect=None) -> int:
    """대상의 권한 · 속성을 지키며 바꾼다 → 0 또는 오류 번호. 실패해도 대상은 그 자리에 있다. 하드 링크를 쓸 수 없는
    위치에서만 쓴다 — 바꾸는 사이 대상이 아주 잠깐 없어진다.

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
                raise OriginalMovedError(
                    "저장하는 동안 파일이 외부에서 변경되었습니다. 외부에서 변경된 파일은 다음 위치에 "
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
        raise OriginalMovedError("파일을 저장하지 못했습니다. 원래 파일은 다음 위치에 보관되어 있습니다.\n"
                                 + old) from e


# 대상 파일마다의 잠금 — 한 파일을 두 탭이 함께 저장하면, 둘 다 '그대로다' 를 확인한 뒤 차례로 덮어 앞 저장이 사라진다
_REPLACING: dict = {}


def _same_file_key(path: str) -> str:
    """같은 파일이면 표기가 달라도(짧은 폴더 이름 · 정션 · 대소문자 · \\\\?\\ 접두어) 같은 글자."""
    real = os.path.realpath(path)
    if real.startswith("\\\\?\\UNC\\"):
        real = "\\\\" + real[8:]
    elif real.startswith("\\\\?\\"):
        real = real[4:]
        real = os.path.realpath(real) if os.path.exists(real) else real      # 접두어를 붙인 경로는 짧은 이름을 풀지 않는다
    return os.path.normcase(real)


def replace_file(src: str, dst: str, timeout: float = 3.0, *, expect=None):
    """다 쓴 임시 파일로 원본을 바꾼다 → 바꾼 뒤의 file_stat. Windows 는 누가 원본을 **읽는 중이면** 바꾸지 못한다 —
    시트 탭 색칠처럼 뒤에서 읽던 것이 끝나길 잠깐 기다린다. 계속 막혀 있으면 오류를 낸다.

    expect = {경로: file_stat} 을 주면 바꾸기 직전마다(기다린 뒤에도) 확인하고, 다르면 바꾸지 않고
    FileChangedError 를 낸다."""
    end = time.monotonic() + timeout
    tries = 0
    lock = _REPLACING.setdefault(_same_file_key(dst), threading.Lock())
    while True:
        with lock:
            changed = changed_file(expect)
            if changed is not None:
                raise FileChangedError(changed)
            late = time.monotonic() >= end
            err = 0
            if sys.platform == "win32" and os.path.isfile(dst) and not os.path.islink(dst):
                err = _open_for_writing(dst) or _swap_linked(src, dst, expect, end)
                if err is None:
                    err = _swap_keeping(src, dst, expect)
                if not err:
                    return file_stat(dst)
                tries += err not in _IN_USE
                late = late or err == _ACCESS_DENIED and tries > 5   # 사용 중이 아니라 권한 문제다 — 기다려도 풀리지 않는다
            # 막힌 것이 풀리길 기다린다. 그 밖(지원하지 않는 파일 시스템 등)은 바로, 끝내 안 되면 마지막에 os.replace 로.
            if late or not (err in _IN_USE or tries < _RETRIES.get(err, 0)):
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
    if not exists and _temp_unusable(tmp):
        return _write_new(src, dst)              # 잃을 내용이 없다 — 바로 만들고, 실패하면 지운다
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
