# -*- coding: utf-8 -*-
"""두 통합문서의 매크로 코드가 다른가 — macros_differ(path_a, path_b).

Excel 은 매크로를 고치지 않아도 저장할 때마다 vbaProject.bin 의 캐시를 다시 쓴다. 바이트로 비교하면 다시 저장했을
뿐인 파일이 모두 다르게 나오므로 모듈의 코드 글자만 꺼내 비교한다. 폼의 배치와 참조 라이브러리는 보지 않는다.

파일이 손상되었거나 일부러 꾸며졌을 수 있다. 읽는 크기 · 푸는 크기 · 섹터를 따라가는 횟수를 모두 제한하고, 읽지 못하면
다르다고 하지 않는다. [MS-CFB](복합 파일) · [MS-OVBA](압축)의 필요한 부분만 읽는다.
"""
import re
import struct
import zipfile

from .logutil import log

_PART = "xl/vbaproject.bin"
_MAX_BIN = 32 << 20             # vbaProject.bin 의 크기
_MAX_CODE = 16 << 20            # 모듈 코드를 모두 푼 크기
_SPECIAL = 0xFFFFFFFA           # 이 이상의 섹터 번호는 끝 · 빈 자리 표지


def macros_differ(path_a: str, path_b: str) -> bool:
    """두 .xlsx/.xlsm 의 매크로 코드가 다르면 True. 한쪽에만 코드가 있어도 True 다. 예외를 던지지 않는다 — 매크로를
    읽지 못했거나 통합문서가 아니면 False 다."""
    try:
        a, b = _part(path_a), _part(path_b)
        return a != b and _codes(a) != _codes(b)
    except Exception:  # noqa: BLE001 - 알 수 없으면 알리지 않는다
        log.debug("매크로를 비교하지 못했습니다: %s · %s", path_a, path_b, exc_info=True)
        return False


def _part(path) -> bytes:
    """vbaProject.bin 의 바이트. 매크로가 없으면 b""."""
    with zipfile.ZipFile(path) as z:
        name = next((n for n in z.namelist() if n.lower() == _PART), None)
        if name is None:
            return b""
        with z.open(name) as f:
            data = f.read(_MAX_BIN + 1)
    if len(data) > _MAX_BIN:
        raise ValueError("vbaProject size")
    return data


def _codes(data: bytes) -> dict:
    """{모듈 이름: 비교할 코드}. 코드가 없는 모듈(시트를 추가하면 저절로 생긴다)은 넣지 않는다."""
    if not data:
        return {}
    out, found, room = {}, False, _MAX_CODE
    for name, raw in _streams(data):
        at = max((m.start() for m in _MODULE.finditer(raw)), default=None)
        if at is not None:
            found = True
            code = _decompress(raw, at, room)
            room -= len(code)
            code = _plain(code)
            if code:
                out[name] = code
    if not found:
        raise ValueError("no modules")
    return out


# 압축된 모듈 코드의 시작 — 코드는 늘 'Attribute VB_Name' 으로 시작한다. 스트림의 앞부분은 실행용 캐시다.
_MODULE = re.compile(rb"\x01..\x00Attribut\x00e ", re.S)
_ATTRIBUTE = re.compile(rb"^Attribute [^\r\n]*(?:\r\n?|\n|$)", re.M)
_PIECE = re.compile(rb'"[^"\r\n]*"|[^"]+')


def _plain(code: bytes) -> bytes:
    """비교할 글자 — 화면에 보이지 않는 Attribute 줄을 빼고, 문자열 밖은 소문자로 바꾼다(VBA 편집기는 한 곳에서 고친
    이름의 대소문자를 모든 모듈에서 맞춰 바꾼다)."""
    code = _ATTRIBUTE.sub(b"", code).strip()
    return _PIECE.sub(lambda m: m.group() if m.group()[:1] == b'"' else m.group().lower(), code)


def _streams(data: bytes):
    """복합 파일의 스트림 (이름, 바이트)를 차례로 준다."""
    if data[:8] != b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        raise ValueError("signature")
    shift, mini_shift = struct.unpack_from("<HH", data, 30)
    if shift not in (9, 12) or mini_shift != 6:
        raise ValueError("sector size")
    size, mini_size = 1 << shift, 1 << mini_shift
    n_fat, dir_at = struct.unpack_from("<II", data, 44)
    cutoff, mini_at = struct.unpack_from("<II", data, 56)
    difat_at = struct.unpack_from("<I", data, 68)[0]
    n_sectors = len(data) // size

    def sector(i):
        return data[(i + 1) * size:(i + 2) * size]

    def numbers(raw):
        return struct.unpack_from("<%dI" % (len(raw) // 4), raw)

    difat = list(struct.unpack_from("<109I", data, 76))
    while difat_at < _SPECIAL and len(difat) <= n_sectors:
        *more, difat_at = numbers(sector(difat_at))
        difat += more
    fat = []
    for i in difat[:n_fat]:
        if i < _SPECIAL and len(fat) < n_sectors:       # 표가 파일의 섹터 수를 넘으면 더 볼 필요가 없다
            fat += numbers(sector(i))

    def chain(i, table, read, limit):
        """i 에서 시작하는 섹터들을 이은 바이트, limit 까지. 서로 물고 도는 연결도 limit 에서 끝난다."""
        out = bytearray()
        while i < _SPECIAL and len(out) < limit:
            piece = read(i)
            if not piece:
                raise ValueError("sector")
            out += piece
            i = table[i]
        return bytes(out[:limit])

    entries, dirs = [], chain(dir_at, fat, sector, len(data))
    for at in range(0, len(dirs) - 127, 128):
        name_len, kind = struct.unpack_from("<HB", dirs, at + 64)
        start, length = struct.unpack_from("<II", dirs, at + 116)
        entries.append((dirs[at:at + max(min(name_len, 64) - 2, 0)].decode("utf-16-le", "replace"), kind, start, length))
    mini = chain(entries[0][2], fat, sector, len(data))
    mini_fat = numbers(chain(mini_at, fat, sector, len(mini) // mini_size * 4))
    room = len(data)                                    # 스트림은 겹치지 않으므로 합해도 파일보다 클 수 없다
    for name, kind, start, length in entries:
        if kind == 2 and length:
            room -= length
            if room < 0:
                raise ValueError("stream size")
            if length < cutoff:
                yield name, chain(start, mini_fat, lambda i: mini[i * mini_size:(i + 1) * mini_size], length)
            else:
                yield name, chain(start, fat, sector, length)


def _decompress(data: bytes, at: int, limit: int) -> bytes:
    """at(서명 자리)에서 시작하는 압축을 푼다. 토막 하나는 4096바이트, 전체는 limit 을 넘을 수 없다."""
    at += 1
    out = bytearray()
    while at + 2 <= len(data):
        head = struct.unpack_from("<H", data, at)[0]
        if head >> 12 & 7 != 3:
            break
        end = min(at + (head & 0xFFF) + 3, len(data))
        at += 2
        base = len(out)
        if not head & 0x8000:                           # 압축하지 않은 토막
            out += data[at:at + 4096]
            at += 4096
        while head & 0x8000 and at < end:
            flags = data[at]
            at += 1
            for bit in range(8):
                if at >= end:
                    break
                if not flags >> bit & 1:
                    out.append(data[at])
                    at += 1
                    continue
                token = struct.unpack_from("<H", data, at)[0]
                at += 2
                bits = max((len(out) - base - 1).bit_length(), 4)
                n, back = (token & 0xFFFF >> bits) + 3, (token >> 16 - bits) + 1
                src = len(out) - back
                if src < base or len(out) + n - base > 4096:
                    raise ValueError("copy token")
                piece = out[src:src + n]
                out += (piece * (n // back + 1))[:n]    # 자기 뒤를 물고 도는 되풀이
        if len(out) > limit:
            raise ValueError("code size")
    return bytes(out)
