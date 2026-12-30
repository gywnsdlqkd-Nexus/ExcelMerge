# -*- coding: utf-8 -*-
"""파일 오류 → (원인, 할 일). 열기 · 비교 · 저장 · 폴더 비교 · 폴더 병합 · 업데이트가 같이 쓴다.

예외의 글자만으로는 원인을 알 수 없다 — Python 은 '사용 중' 과 '권한 없음' 을 같은 PermissionError 로 주고, 읽기
도구가 실패하면 openpyxl 이 다시 읽다 난 오류('File is not a zip file')만 남는다. 그래서 실패한 **뒤에** 그 파일을 한 번
더 열어 Windows 오류 번호와 앞부분을 본다. 정상 파일은 이 모듈을 거치지 않는다.

확인한 것만 단정한다. 모르면 ("", "") 이고, 화면은 '오류 정보: 원문' 을 끝줄에 붙인다.
"""
import errno
import json
import os
import re
import sys
import zipfile
import zlib

from .file_replace import _try_open
from .merge_notes import READ_ONLY_HINT, is_read_only

_READ, _WRITE = 0x80000000, 0x40000000
_SHARE_ALL = 7
_OS_ERROR = re.compile(r"\(os error (\d+)\)")
_ERRNO = {errno.ENOENT: 2, errno.EACCES: 5, errno.EPERM: 5, errno.ENOSPC: 112, errno.ENOTDIR: 267}

_USED = ("다른 프로그램에서 사용 중인 파일입니다.", "파일을 닫은 후 다시 시도하세요.")
_MISSING = ("파일을 찾을 수 없습니다.", "경로를 확인하세요.")
_OFFLINE = ("드라이브 또는 네트워크 위치에 연결할 수 없습니다.", "연결 상태를 확인하세요.")
_FULL = ("디스크 공간이 부족합니다.", "파일 위치와 임시 폴더 드라이브의 여유 공간을 확인하세요.")
_LONG = ("경로가 너무 깁니다.", "폴더 이름을 줄이거나 상위 폴더로 옮기세요.")
_NO_READ = ("파일에 접근할 수 없습니다.", "읽기 권한이 있는지 확인하세요.")
_CODES = {2: _MISSING, 3: _MISSING, 123: _MISSING, 161: _MISSING, 5: _NO_READ, 32: _USED, 33: _USED, 1224: _USED,
          112: _FULL, 39: _FULL, 206: _LONG,
          **dict.fromkeys((21, 51, 53, 55, 59, 64, 65, 67, 121, 1167, 1203, 1231, 1232), _OFFLINE)}
_NO_WRITE = ("다른 프로그램에서 사용 중이거나 쓰기 권한이 없을 수 있습니다.", "파일을 닫거나 권한을 확인하세요.")
_BROKEN = ("파일이 손상되었거나 일부가 누락되었습니다.", "원본 파일을 다시 복사하거나 다운로드하세요.")
_MID_WRITE = ("파일이 손상되었거나 저장 중일 수 있습니다.", "잠시 후 새로고침(F5)하세요.")
_MAYBE_BROKEN = "파일이 손상되었거나 지원하지 않는 내용이 있을 수 있습니다. Excel에서 열리는지 확인하세요."
_RESAVE = "Excel에서 열리면 .xlsx로 저장한 후 다시 비교하세요."


class Failure(str):
    """화면에 보일 오류 — 글자 자체가 창 본문이고 line 은 상태바 한 줄."""
    line = ""


def explained(exc, *reason):
    """이미 사용자에게 보일 문장을 담은 예외로 표시한다 → 받은 예외. raise explained(ValueError("…"))
    reason = 원인, 할 일 — 주면 읽기 실패 안내가 예외의 글자 대신 어느 파일인지와 함께 이것을 쓴다."""
    exc.explained = reason or True
    return exc


def _origin(exc):
    """읽기 도구가 실패해 openpyxl 로 다시 읽다 난 오류면 처음 오류(뒤의 것은 .xls 를 모른다는 말뿐이다)."""
    first = exc.__context__
    return first if first is not None and "calamine" in type(first).__module__ else exc


def _code(exc) -> int:
    """예외가 말하는 Windows 오류 번호(모르면 0)."""
    m = _OS_ERROR.search(str(exc))
    if m:
        return int(m.group(1))
    if not isinstance(exc, OSError):
        return 0
    return getattr(exc, "winerror", None) or _ERRNO.get(exc.errno, 0)


def _open_code(path: str, access: int) -> int:
    """지금 path 를 열어 본 Windows 오류 번호. 열리면 0."""
    if sys.platform != "win32":
        try:
            open(path, "rb" if access == _READ else "r+b").close()
            return 0
        except OSError as e:
            return _code(e)
    return _try_open(path, access, _SHARE_ALL)


def _system(code: int, path: str):
    """Windows 오류 번호 → (원인, 할 일). 모르는 번호면 None."""
    if code in (2, 3) and path:
        full = os.path.abspath(path)
        root = os.path.splitdrive(full)[0]
        if root and not os.path.isdir(root + os.sep):
            return _OFFLINE
        if len(full) >= 260:
            return ("파일을 찾을 수 없거나 경로가 너무 깁니다.", _LONG[1])
    return _CODES.get(code)


def read_reason(exc, path: str):
    """path 를 읽다 exc 가 났다 → (원인, 할 일). 모르면 ("", "")."""
    if isinstance(getattr(exc, "explained", None), tuple):
        return exc.explained
    if isinstance(exc, MemoryError):
        return "메모리가 부족합니다.", "다른 프로그램을 닫은 후 다시 시도하세요."
    if _code(exc) in (112, 39):                     # 읽던 중 임시 폴더가 찼다 — 파일은 멀쩡하다
        return _FULL
    if not path:
        return "", ""
    if os.path.isdir(path):
        return "파일이 아니라 폴더입니다.", "비교할 파일을 선택하세요."
    # 지금은 열리면 예외가 말한 번호를 쓴다(그 사이 잠금이 풀렸다)
    code = _open_code(path, _READ) or _code(_origin(exc)) or _code(exc)
    return _system(code, path) or _content(exc, path)


def _content(exc, path: str):
    """열리는 파일의 내용 때문에 난 오류."""
    from . import loaders
    ext = os.path.splitext(path)[1].lower()
    try:
        with open(path, "rb") as f:
            head = f.read(8)
    except OSError:
        return "", ""
    if not head:
        return "빈 파일(0바이트)입니다.", "원본 파일을 확인하세요."
    if ext == ".json":
        if isinstance(exc, json.JSONDecodeError):
            return f"JSON 형식이 올바르지 않습니다({exc.lineno}행 {exc.colno}열).", "해당 위치를 수정한 후 다시 비교하세요."
        return "", ""
    if ext in loaders.SUPPORTED_EXTS and ext not in loaders.EXCEL_EXTS:
        return "", ""
    ole, zipped = head == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1", head[:4] == b"PK\x03\x04"
    if ole and _encrypted(path):
        return "암호화된 통합 문서입니다.", "Excel에서 보호를 해제하고 저장한 후 다시 비교하세요."
    if zipped and not zipfile.is_zipfile(path):
        return _BROKEN
    if zipped and isinstance(exc, (zipfile.BadZipFile, zlib.error)):
        return _MID_WRITE                          # 지금은 zip 구조가 온전하다 — 손상으로 단정하지 않는다
    if ext not in loaders.EXCEL_EXTS:
        return ("지원하지 않는 파일 형식입니다.",
                "Excel(.xlsx, .xlsm, .xls, .xlsb), CSV, TSV, JSON, uasset 파일을 선택하세요.")
    if (zipped if ext == ".xls" else ole):
        return f"파일 확장자({ext})와 실제 형식이 다릅니다.", _RESAVE
    if not ole and not zipped:
        return "지원하는 Excel 통합 문서 형식이 아닙니다.", _RESAVE
    return "", _MAYBE_BROKEN


def _encrypted(path: str) -> bool:
    from .loaders import _get_calamine
    try:
        _get_calamine().load_workbook(path).close()
    except Exception as e:
        return type(e).__name__ == "PasswordError"
    return False


def write_reason(exc, path: str):
    """path 에 쓰다 exc 가 났다 → (원인, 할 일)."""
    if isinstance(exc, MemoryError):
        return read_reason(exc, path)
    code = _code(exc)
    if not code and isinstance(exc, PermissionError):
        code = 5
    if not code:
        return "", ""
    if code == 5:
        if is_read_only(path):
            cause, _, todo = READ_ONLY_HINT.partition(" 파일입니다. ")
            return cause + " 파일입니다.", todo
        now = _open_code(path, _WRITE)
        if now in (32, 33, 1224):
            return _USED
        name = getattr(exc, "filename", None)
        # filename2 가 있으면 만들기가 아니라 이름 바꾸기가 거절된 것이다
        if not now and name and name != path and not exc.filename2 and not os.path.lexists(name):
            return "파일이 있는 폴더에 임시 파일을 만들지 못했습니다.", "폴더의 쓰기 권한을 확인하세요."
        return _NO_WRITE
    return _system(code, path) or ("", "")


def raw(exc) -> str:
    exc = _origin(exc)
    text = str(exc).strip()
    return text if isinstance(exc, OSError) and text else f"{type(exc).__name__}: {text}".rstrip(": ")


def _failure(head: str, path: str, exc, reason) -> Failure:
    cause, todo = reason
    body = f"{cause} {todo}" if cause else todo if exc is None else f"{todo + chr(10) if todo else ''}오류 정보: {raw(exc)}"
    out = Failure(f"{head}\n{path}\n\n{body}" if path else f"{head}\n\n{body}")
    name = os.path.basename(path)
    out.line = head.rstrip(".") + (f": {name}" if name else "") + (f"  | {cause}" if cause else "")
    return out


def _told(exc) -> Failure:
    """이미 완결된 문장을 담은 예외 — 창에는 그 문장 그대로, 상태바에는 첫 줄만."""
    out = Failure(str(exc))
    line = out.split("\n")[0]
    out.line = (line.rpartition(". ")[0] or line if line.endswith(":") else line).rstrip(".")     # '… 보관 위치:' 는 창에만
    return out


def read_failure(exc, path: str = "", who: str = "", shown: str = ""):
    """읽기 실패 안내. who = 'A 파일을' 처럼 조사까지, shown = 사본을 읽었을 때 사용자가 아는 경로.
    이미 완결된 문장을 담은 예외(explained)는 그 문장 그대로다."""
    if getattr(exc, "explained", False) is True:
        return _told(exc)
    return _failure(f"{who or '파일을'} 불러오지 못했습니다.", shown or path, exc, read_reason(exc, path))


def save_failure(exc, path: str, sources=()):
    """저장 실패 안내. sources = 값과 서식을 가져오는 파일 — 그 파일 때문이면 그 파일로 알린다."""
    if getattr(exc, "explained", False):
        return _told(exc)
    source = getattr(exc, "filename", None)
    if source and source in sources:
        return _failure("값을 가져올 파일을 불러오지 못했습니다.", source, exc, read_reason(exc, source))
    return _failure("파일을 저장하지 못했습니다.", path, exc, write_reason(exc, path))


def copy_line(exc, src: str, dst: str) -> str:
    """폴더 병합 실패 목록의 한 줄(원인만). 모르면 원문."""
    if getattr(exc, "explained", False):
        return str(exc)
    if getattr(exc, "filename", None) == src:
        return read_reason(exc, src)[0] or str(exc)
    if os.path.isdir(dst):
        return "같은 이름의 폴더가 있습니다."
    parent = os.path.dirname(dst)
    while parent and not os.path.lexists(parent) and parent != os.path.dirname(parent):
        parent = os.path.dirname(parent)
    if os.path.isfile(parent):
        return "폴더를 만들 자리에 같은 이름의 파일이 있습니다."
    return write_reason(exc, dst)[0] or str(exc)


def folder_failure(path: str):
    """path 폴더의 목록을 볼 수 없으면 그 안내, 볼 수 있으면 None."""
    try:
        os.scandir(path).close()
        return None
    except OSError as e:
        code = _code(e)
    if code == 267:
        reason = "폴더가 아닌 파일입니다.", "비교할 폴더를 선택하세요."
    elif code == 5 or not _system(code, path):
        reason = "폴더에 접근할 수 없습니다.", "접근 권한을 확인하세요."
    else:
        cause, todo = _system(code, path)
        reason = cause.replace("파일을 찾을", "폴더를 찾을"), todo.replace("파일이", "폴더가")
    return _failure("폴더를 불러오지 못했습니다.", path, None, reason)


def not_a_file(path: str, who: str) -> Failure:
    """3파일 비교에 넘어온, 파일이 아닌 경로(없음 · 폴더 · nul 같은 장치 이름)."""
    exc, reason = None, ("비교할 파일이 지정되지 않았습니다.", "3파일 비교에는 세 파일이 모두 필요합니다.")
    try:
        open(path, "rb").close()
    except OSError as e:
        exc, reason = e, read_reason(e, path)
    return _failure(f"{who} 불러오지 못했습니다.", path, exc, reason)


def path_failure(path: str) -> Failure:
    """경로 입력란에 넣은 경로가 파일도 폴더도 아니다."""
    reason = _system(_open_code(path, _READ), path)
    if reason in (None, _MISSING):
        return _failure("파일 또는 폴더를 찾을 수 없습니다.", path, None, ("", "경로를 확인하세요."))
    return _failure("경로를 찾을 수 없습니다.", path, None, reason)


def download_reason(exc) -> str:
    """업데이트 다운로드 실패 → 창에 보일 문장."""
    import http.client
    import ssl
    import urllib.error
    if isinstance(exc, urllib.error.HTTPError) and exc.code == 407:
        return "프록시 서버의 인증이 필요합니다(HTTP 407). 네트워크 관리자에게 문의하세요."
    if isinstance(exc, urllib.error.HTTPError):
        return f"서버에서 업데이트 파일을 받지 못했습니다(HTTP {exc.code}). 잠시 후 다시 시도하세요."
    if _code(exc) in (112, 39):
        return " ".join(_FULL)
    if isinstance(exc, ssl.SSLCertVerificationError) or isinstance(getattr(exc, "reason", None), ssl.SSLCertVerificationError):
        return "서버의 보안 인증서를 확인하지 못했습니다. PC의 날짜와 시간을 확인하세요."
    if isinstance(exc, PermissionError):
        return "임시 폴더에 접근하지 못했습니다. 폴더의 권한을 확인하세요."
    if isinstance(exc, (ssl.SSLError, urllib.error.URLError, TimeoutError, ConnectionError, http.client.HTTPException)):
        return "서버에 연결하지 못했습니다. 네트워크 연결을 확인하세요."
    return str(exc) if getattr(exc, "explained", False) else f"오류 정보: {raw(exc)}"
