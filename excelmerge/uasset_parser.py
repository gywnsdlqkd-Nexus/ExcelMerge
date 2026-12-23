"""UE5 DataTable .uasset 바이너리 파서 (excel_diff_merge.py에서 분리)."""
import hashlib
import struct

from .constants import bool_to_str
from .logutil import log


_UASSET_MAGIC = 0x9E2A83C1

# --- 포맷/안전 한계 상수 ---
NAME_HASH_LEN_CANDIDATES = (8, 4, 0, 16)  # NameTable 엔트리 hash 길이 후보 (UE 버전별 변형)
MAX_ASCII_NAME_BYTES = 8192  # NameTable ASCII FString 길이 상한
MAX_UTF16_NAME_BYTES = 16384  # NameTable UTF-16 FString 바이트 길이 상한
MAX_FOLDERNAME_ASCII = 4096  # PackageSummary FolderName ASCII 길이 상한
MAX_FOLDERNAME_UTF16 = 8192  # PackageSummary FolderName UTF-16 바이트 길이 상한
MAX_CUSTOM_VERSIONS = 200  # PackageSummary CustomVersions 개수 상한
MAX_NAME_COUNT = 1_000_000  # PackageSummary name_count 상한
MIN_HEADER_SIZE = 0x40  # 파싱 시도 가능한 최소 헤더 크기
HEURISTIC_SCAN_START = 0x20  # 휴리스틱 NameTable 스캔 시작 offset
HEURISTIC_SCAN_END = 0x400  # 휴리스틱 NameTable 스캔 종료 offset
MAX_HEURISTIC_NAMES = 200_000  # 휴리스틱 스캔 시 name count 상한
MAX_PROP_SIZE = 100 * 1024 * 1024  # PropertyTag size 상한 (100MB)
STRUCT_PROP_SAFETY_LIMIT = 256  # 중첩 struct 내 property 파싱 루프 상한
MAX_ARRAY_COUNT = 1_000_000  # ArrayProperty count 상한
ARRAY_PREVIEW_ITEMS = 5  # 배열 값 미리보기 최대 아이템 수
HEX_PREVIEW_BYTES = 16  # hex 폴백 미리보기 바이트 수
MAX_ROWS = 100_000  # RowMap NumRows 상한
MAX_FNAME_NUMBER = 1024  # RowName FName Number 필드 상한
ROW_SCORE_CAP = 64  # RowMap 후보 검증 시 시도할 최대 row 수
ROW_PROP_SAFETY_LIMIT = 1000  # row 1개당 property 파싱 루프 상한
MAX_ROW_PROP_SIZE = 1024 * 1024  # RowMap 첫 PropertyTag size 상한 (1MB)
MAX_SOFT_PATHS = 1_000_000  # PackageSummary SoftObjectPathsCount 상한

# FText 의 히스토리 종류(ETextHistoryType)와 남길 플래그
TEXT_NONE = -1               # 빈 글자 또는 번역하지 않는 글자
TEXT_BASE = 0                # 네임스페이스 + 키 + 원문
TEXT_STRING_TABLE = 11       # 문자열표 이름(FName) + 키
TEXT_CULTURE_INVARIANT = 2   # 나머지 플래그는 만들어진 경로 표시라 내용이 아니다

# 태그 없이 숫자만 이어 쓰는 엔진 struct → 가능한 바이트 수(float · double 판).
# 이름표를 가리키는 값이 없는 것만 적는다 — 바이트가 같으면 내용이 같고, 다르면 내용이 다르다.
_RAW_STRUCT_SIZES = {
    "Vector": (12, 24), "Rotator": (12, 24), "Vector2D": (8, 16), "Vector4": (16, 32),
    "LinearColor": (16,), "DeprecateSlateVector2D": (8,), "Box2f": (17,),
}

# UE5 패키지 버전 중 소프트 경로 직렬화가 바뀐 두 지점 (EUnrealEngineObjectUE5Version)
UE5_SOFTPATH_TOP_LEVEL = 1007  # FSOFTOBJECTPATH_REMOVE_ASSET_PATH_FNAMES: 경로 = 패키지 FName + 에셋 FName
UE5_SOFTPATH_LIST = 1008       # ADD_SOFTOBJECTPATH_LIST: 값에는 헤더 테이블의 int32 인덱스만 쓴다

# 임포트(다른 에셋을 가리키는 참조) · 익스포트(오브젝트 본문) 테이블의 모양이 바뀐 지점
UE4_LARGE_EXPORT = 511         # 64BIT_EXPORTMAP_SERIALSIZES
UE4_LOCALIZATION_ID = 516      # ADDED_PACKAGE_SUMMARY_LOCALIZATION_ID
UE4_IMPORT_PACKAGE_NAME = 520  # NON_OUTER_PACKAGE_IMPORT
UE5_OPTIONAL_IMPORT = 1003     # OPTIONAL_RESOURCES
UE5_COMPLETE_TYPE_NAME = 1012  # PROPERTY_TAG_COMPLETE_TYPE_NAME: 이 파서가 모르는 태그 형식
PKG_FILTER_EDITOR_ONLY = 0x80000000
MAX_OBJECTS = 1_000_000

# 배열 · 맵에 태그 없이 이어지는 숫자 타입 → struct 형식 문자
_SCALAR_CODES = {
    "Int8Property": "b", "Int16Property": "h", "IntProperty": "i", "Int64Property": "q",
    "UInt16Property": "H", "UInt32Property": "I", "UInt64Property": "Q",
    "FloatProperty": "f", "DoubleProperty": "d",
}

# 값이 이름 · 경로인 타입 — 대소문자를 가리지 않는다
_NAME_TYPES = {"NameProperty", "EnumProperty", "ByteProperty", "ObjectProperty", "SoftObjectProperty"}

# 전부 풀지 못한 표의 끝에 붙이는 행 · 열
UNREAD_ROW = "(표시할 수 없는 행)"
UNREAD_COL = "(표시할 수 없는 내용)"


def _read_fstring(buf: bytes, offset: int) -> tuple[str, int]:
    """UE FString 디코드 — Int32 length + (ASCII | UTF-16LE) + null terminator.
    음수 length는 UTF-16, 양수는 ASCII. 길이에 null terminator 포함.
    반환: (문자열, 다음 offset). 실패 시 ("", offset+4)로 진행해 풀 손상 시에도
    가능한 한 많은 엔트리를 노출.
    """
    if offset + 4 > len(buf):
        return "", offset + 4
    (n,) = struct.unpack_from("<i", buf, offset)
    offset += 4
    if n == 0:
        return "", offset
    if n > 0:
        # ASCII (length 에 null 포함)
        end = offset + n
        if end > len(buf):
            return "", offset
        raw = buf[offset:end - 1] if n >= 1 else b""
        try:
            s = raw.decode("ascii", errors="replace")
        except Exception:
            s = ""
        return s, end
    # UTF-16
    count = -n
    end = offset + count * 2
    if end > len(buf):
        return "", offset
    raw = buf[offset:end - 2] if count >= 1 else b""
    try:
        s = raw.decode("utf-16-le", errors="replace")
    except Exception:
        s = ""
    return s, end


class _UAssetParseError(Exception):
    """uasset DataTable 본격 파싱 실패 — 호출자가 폴백 경로로 전환."""


_KNOWN_PROP_TYPES = {
    "IntProperty", "Int8Property", "Int16Property", "Int64Property",
    "UInt16Property", "UInt32Property", "UInt64Property", "ByteProperty",
    "BoolProperty", "FloatProperty", "DoubleProperty",
    "NameProperty", "StrProperty", "TextProperty", "ObjectProperty",
    "SoftObjectProperty", "EnumProperty", "StructProperty",
    "ArrayProperty", "MapProperty", "SetProperty",
}


def _try_decode_name_table(
    buf: bytes, off: int, count: int, hash_len: int,
) -> tuple[list[str], int] | None:
    """주어진 (offset, count, hash_len) 조합으로 NameTable 엄격 디코드.
    각 엔트리: FString(4B len + bytes + null) + hash_len bytes.
    잘못된 length가 1개라도 나오면 None — drift 누적으로 흡수되는 가짜 통과 차단.
    """
    decoded: list[str] = []
    cur = off
    n_buf = len(buf)
    for _ in range(count):
        if cur + 4 > n_buf:
            return None
        n = struct.unpack_from("<i", buf, cur)[0]
        cur += 4
        if n > 0:
            byte_len = n
            if byte_len > MAX_ASCII_NAME_BYTES or cur + byte_len > n_buf:
                return None
            try:
                s = buf[cur:cur + byte_len - 1].decode("utf-8", errors="replace")
            except Exception:
                return None
            cur += byte_len
        elif n < 0:
            byte_len = (-n) * 2
            if byte_len > MAX_UTF16_NAME_BYTES or cur + byte_len > n_buf:
                return None
            try:
                s = buf[cur:cur + byte_len - 2].decode("utf-16-le", errors="replace")
            except Exception:
                return None
            cur += byte_len
        else:
            s = ""
        cur += hash_len
        if cur > n_buf:
            return None
        decoded.append(s)
    return decoded, cur


def _find_object_tables(buf: bytes, off: int, ue4: int, ue5: int, flags: int) -> dict:
    """요약의 뒷부분에서 임포트 테이블의 자리와 익스포트(오브젝트 본문)의 범위를 읽는다.

    모르는 버전이거나 값이 맞지 않으면 빈 채로 둔다 — 참조를 번호로 보이고 끝 확인을 건너뛸 뿐이다."""
    out = {"import_count": 0, "import_offset": 0, "import_size": 0, "exports": []}
    if ue4 < UE4_LARGE_EXPORT or ue5 >= UE5_COMPLETE_TYPE_NAME:
        return out
    editor = not flags & PKG_FILTER_EDITOR_ONLY
    try:
        if ue4 >= UE4_LOCALIZATION_ID and editor:
            _loc, off = _read_fstring(buf, off)
        _gc, _go, e_count, e_off, i_count, i_off, depends = struct.unpack_from("<7i", buf, off)
        size = 28 + (8 if ue4 >= UE4_IMPORT_PACKAGE_NAME and editor else 0) \
            + (4 if ue5 >= UE5_OPTIONAL_IMPORT else 0)
        if 0 < i_count <= MAX_OBJECTS and 0 < i_off <= len(buf) - i_count * size:
            out.update(import_count=i_count, import_offset=i_off, import_size=size)
        # 익스포트 항목의 크기는 버전마다 다르다 — 바로 뒤에 오는 depends 테이블까지의 거리로 구한다.
        if 0 < e_count <= MAX_OBJECTS and 0 < e_off < depends and (depends - e_off) % e_count == 0:
            step = (depends - e_off) // e_count
            ranges = []
            for i in range(e_count):
                length, start = struct.unpack_from("<qq", buf, e_off + i * step + 28)
                ranges.append((start, start + length))
            if step >= 44 and all(0 < a <= b <= len(buf) for a, b in ranges):
                out["exports"] = ranges
    except struct.error:
        pass
    return out


def _parse_package_summary(buf: bytes) -> dict | None:
    """UE5 PackageFileSummary 정확 파싱 — LegacyFileVersion <= -8 대상.
    반환: {name_count, name_offset, total_header_size, ...} 또는 None (실패).
    """
    try:
        if len(buf) < MIN_HEADER_SIZE:
            return None
        off = 0
        magic = struct.unpack_from("<I", buf, off)[0]; off += 4
        if magic != _UASSET_MAGIC:
            return None
        legacy = struct.unpack_from("<i", buf, off)[0]; off += 4
        if legacy > 0 or legacy < -10:
            return None
        # legacy_ue3_version (항상 존재, -7 이전엔 없지만 보통은 있음)
        off += 4  # legacy_ue3_version
        file_version_ue4 = struct.unpack_from("<i", buf, off)[0]; off += 4
        file_version_ue5 = 0
        if legacy <= -8:
            file_version_ue5 = struct.unpack_from("<i", buf, off)[0]; off += 4
        off += 4  # file_version_licensee_ue4
        # CustomVersions Array (count + count * 20bytes)
        custom_count = struct.unpack_from("<i", buf, off)[0]; off += 4
        if custom_count < 0 or custom_count > MAX_CUSTOM_VERSIONS:
            return None
        off += custom_count * 20
        if off + 8 > len(buf):
            return None
        total_header_size = struct.unpack_from("<i", buf, off)[0]; off += 4
        if total_header_size <= 0 or total_header_size > len(buf):
            return None
        # FolderName FString
        fn_len = struct.unpack_from("<i", buf, off)[0]; off += 4
        if fn_len > 0:
            if fn_len > MAX_FOLDERNAME_ASCII or off + fn_len > len(buf):
                return None
            off += fn_len
        elif fn_len < 0:
            sz = (-fn_len) * 2
            if sz > MAX_FOLDERNAME_UTF16 or off + sz > len(buf):
                return None
            off += sz
        if off + 12 > len(buf):
            return None
        package_flags = struct.unpack_from("<I", buf, off)[0]; off += 4
        name_count = struct.unpack_from("<i", buf, off)[0]; off += 4
        name_offset = struct.unpack_from("<i", buf, off)[0]; off += 4
        if name_count <= 0 or name_count > MAX_NAME_COUNT:
            return None
        if name_offset <= 0 or name_offset >= len(buf):
            return None
        soft_count, soft_offset = 0, 0
        if file_version_ue5 >= UE5_SOFTPATH_LIST:
            if off + 8 > len(buf):
                return None
            soft_count, soft_offset = struct.unpack_from("<ii", buf, off); off += 8
            if soft_count < 0 or soft_count > MAX_SOFT_PATHS:
                return None
        return {
            **_find_object_tables(buf, off, file_version_ue4, file_version_ue5, package_flags),
            "name_count": name_count,
            "name_offset": name_offset,
            "total_header_size": total_header_size,
            "legacy": legacy,
            "file_version_ue5": file_version_ue5,
            "soft_count": soft_count,
            "soft_offset": soft_offset,
        }
    except Exception:
        return None


def _scan_name_table(buf: bytes) -> tuple[list[str], int, int]:
    """NameTable 디코드 — 1차로 정확 파싱, 2차로 휴리스틱(1바이트 step).
    반환: (names, name_offset, name_data_end). 실패 시 _UAssetParseError.
    """
    if len(buf) < MIN_HEADER_SIZE:
        raise _UAssetParseError("buffer too short")

    summary = _parse_package_summary(buf)
    if summary is not None:
        cnt = summary["name_count"]
        off = summary["name_offset"]
        for hash_len in NAME_HASH_LEN_CANDIDATES:
            res = _try_decode_name_table(buf, off, cnt, hash_len)
            if res is not None:
                decoded, end = res
                return decoded, off, end

    best: tuple[list[str], int, int] | None = None
    scan_end = min(len(buf), HEURISTIC_SCAN_END)
    for probe in range(HEURISTIC_SCAN_START, scan_end - 8):
        cnt, off = struct.unpack_from("<ii", buf, probe)
        if cnt <= 0 or cnt > MAX_HEURISTIC_NAMES:
            continue
        if off <= probe or off >= len(buf):
            continue
        for hash_len in NAME_HASH_LEN_CANDIDATES:
            res = _try_decode_name_table(buf, off, cnt, hash_len)
            if res is None:
                continue
            decoded, end = res
            if best is None or len(decoded) > len(best[0]):
                best = (decoded, off, end)
            break

    if best is None or not best[0]:
        raise _UAssetParseError("name table decode failed")
    return best


def _read_fname(buf: bytes, off: int, names: list[str]) -> tuple[str, int]:
    """FName 8B (NameIndex int32 + Number int32) → 문자열.
    Number > 0 이면 'Name_{Number-1}' 형식.
    """
    if off + 8 > len(buf):
        raise _UAssetParseError("fname truncated")
    idx, num = struct.unpack_from("<ii", buf, off)
    if idx < 0 or idx >= len(names):
        raise _UAssetParseError(f"name index out of range: {idx}")
    name = names[idx]
    if num > 0:
        name = f"{name}_{num - 1}"
    return name, off + 8


class _NameTable(list):
    """이름 테이블 + 같은 패키지의 소프트 경로 테이블.

    값 디코드 함수들은 모두 `names` 하나만 받아 내려간다. 소프트 경로는 UE5 1008
    부터 이름처럼 헤더의 테이블을 가리키는 인덱스로 저장되므로, 그 테이블을 같은
    통로로 넘긴다(스레드마다 다른 파일을 읽으므로 모듈 전역에 둘 수 없다).

      soft_paths  None  — 값에 경로가 그대로 들어 있다(1008 이전, 또는 테이블이 빈 패키지)
                  list  — 값은 이 테이블의 int32 인덱스
      imports     다른 에셋을 가리키는 참조의 경로(값은 -1 - 번호). 번호는 저장할 때마다 달라질 수 있다
      ue5         FileVersionUE5 — 인라인 경로가 FName 1개(1007 이전)인지 2개인지 가른다
    """
    soft_paths: list[str] | None = None
    imports: list[str] = []
    ue5: int = 0
    fold: bool = False              # 이름 값을 소문자로 읽는 사본인가(_folded)
    folded: "_NameTable | None" = None


def _folded(names) -> "_NameTable":
    """이름 · 경로 값을 소문자로 읽는 이름 테이블 — 내용 표지를 만들 때 쓴다.

    FName 은 대소문자를 가리지 않아, 같은 이름이 저장할 때마다 'root' · 'Root' 로 달리 적힐 수 있다.
    표지는 어디가 다른지 보여 주지 못하므로 그 차이로 달라지지 않게 한다(글자 값의 대소문자는 남는다)."""
    if getattr(names, "fold", False):
        return names
    out = getattr(names, "folded", None)
    if out is None:
        out = _NameTable(names)
        soft = getattr(names, "soft_paths", None)
        out.soft_paths = None if soft is None else [p.lower() for p in soft]
        out.imports = [p.lower() for p in getattr(names, "imports", ())]
        out.ue5, out.fold = getattr(names, "ue5", 0), True
        if isinstance(names, _NameTable):
            names.folded = out
    return out


def _read_name_value(buf: bytes, off: int, names) -> tuple[str, int]:
    """값으로 쓰인 FName(태그의 이름 · 타입이 아닌 것)."""
    name, off = _read_fname(buf, off, names)
    return (name.lower() if getattr(names, "fold", False) else name), off


def _fmt_soft_path(pkg: str, asset: str, sub: str) -> str:
    """FSoftObjectPath → 언리얼의 레퍼런스 표기 `/Game/Dir/Pkg.Asset[:Sub]`. 빈 경로는 None."""
    if pkg == "None":
        return "None"
    out = f"{pkg}.{asset}" if asset and asset != "None" else pkg
    return f"{out}:{sub}" if sub else out


def _read_soft_path_table(buf: bytes, names: list[str], count: int, offset: int) -> list[str]:
    """헤더의 SoftObjectPaths 테이블. 항목 = 패키지 FName + 에셋 FName + SubPath FString."""
    if offset <= 0 or offset >= len(buf):
        raise _UAssetParseError(f"soft path table offset out of range: {offset}")
    out: list[str] = []
    off = offset
    for _ in range(count):
        pkg, off = _read_fname(buf, off, names)
        asset, off = _read_fname(buf, off, names)
        sub, off = _read_fstring(buf, off)
        out.append(_fmt_soft_path(pkg, asset, sub))
    return out


def _read_import_paths(buf: bytes, names: list[str], summary: dict) -> list[str]:
    """임포트 테이블 → 참조마다 `/Game/Dir/Pkg.Asset[:Sub]` 경로."""
    count, off, size = (summary.get(k, 0) for k in ("import_count", "import_offset", "import_size"))
    entries = []
    for i in range(count):
        at = off + i * size
        outer = struct.unpack_from("<i", buf, at + 16)[0]
        entries.append((outer, _read_fname(buf, at + 20, names)[0]))
    out = []
    for outer, name in entries:
        chain = [name]
        while outer < 0 and len(chain) <= 16:       # 바깥 오브젝트를 따라 패키지까지
            outer, up = entries[-1 - outer]
            chain.append(up)
        chain.reverse()
        out.append(chain[0] + "".join(
            ("." if i == 0 else ":" if i == 1 else ".") + n for i, n in enumerate(chain[1:])))
    return out


def _fmt_object(idx: int, names) -> str:
    """ObjectProperty 값 → `Obj(경로)`. 임포트가 아니거나 경로를 모르면 번호 그대로."""
    imports = getattr(names, "imports", ())
    return f"Obj({imports[-1 - idx]})" if 0 < -idx <= len(imports) else f"Obj({idx})"


def _attach_soft_paths(buf: bytes, names: list[str], summary: dict | None) -> _NameTable:
    """이름 테이블에 소프트 경로 테이블과 임포트 경로를 붙인다.

    테이블이 있어야 하는데 못 읽으면 빈 리스트로 둔다 — 그러면 소프트 값은 인덱스
    조회에 실패해 `soft(4B)` 로 드러난다. 인라인으로 잘못 읽어 **그럴듯한 엉뚱한
    경로**를 보여 주는 것(v226 까지의 버그)보다 낫다.
    """
    table = _NameTable(names)
    if not summary:
        return table
    table.ue5 = summary.get("file_version_ue5", 0)
    count = summary.get("soft_count", 0)
    if table.ue5 >= UE5_SOFTPATH_LIST and count > 0:
        try:
            table.soft_paths = _read_soft_path_table(buf, names, count, summary["soft_offset"])
        except Exception:
            log.warning("uasset 소프트 경로 테이블 디코드 실패", exc_info=True)
            table.soft_paths = []
    try:
        table.imports = _read_import_paths(buf, names, summary)
    except Exception:
        log.warning("uasset 임포트 테이블 디코드 실패", exc_info=True)
    return table


def _read_soft_path(buf: bytes, off: int, names: list[str]) -> tuple[str, int]:
    """SoftObjectProperty 값 1개 → (표기, 다음 offset). 형식은 _read_soft_path_raw."""
    path, off = _read_soft_path_raw(buf, off, names)
    return (path.lower() if getattr(names, "fold", False) else path), off


def _read_soft_path_raw(buf: bytes, off: int, names: list[str]) -> tuple[str, int]:
    """SoftObjectProperty 값 1개 → (표기, 다음 offset).

    UE5 1008 이상은 값이 헤더 테이블의 int32 인덱스 4바이트다. 이를 FName(8바이트)
    으로 읽으면 이름 테이블의 엉뚱한 경로 + 다음 프로퍼티의 이름 번호가 `_N`
    접미사로 붙어 나온다(실측: DT_ContentsList 의 ContentsBGM 전 행).
    """
    soft = getattr(names, "soft_paths", None)
    if soft is not None:
        if off + 4 > len(buf):
            raise _UAssetParseError("soft path index truncated")
        idx = struct.unpack_from("<i", buf, off)[0]
        if not 0 <= idx < len(soft):
            raise _UAssetParseError(f"soft path index out of range: {idx}")
        return soft[idx], off + 4
    if getattr(names, "ue5", 0) >= UE5_SOFTPATH_TOP_LEVEL:
        pkg, off = _read_fname(buf, off, names)
        asset, off = _read_fname(buf, off, names)
        sub, off = _read_fstring(buf, off)
        return _fmt_soft_path(pkg, asset, sub), off
    path, off = _read_fname(buf, off, names)
    sub, off = _read_fstring(buf, off)
    return (f"{path}:{sub}" if sub else path), off


def _read_property_tag(
    buf: bytes, off: int, names: list[str],
) -> tuple[dict | None, int, int]:
    """UPropertyTagged 헤더 1개 파싱.
    반환: (tag_dict | None, value_off, value_end). tag_dict가 None이면 'None' 종료자.
    """
    name, off = _read_fname(buf, off, names)
    if name == "None":
        return None, off, off

    type_name, off = _read_fname(buf, off, names)
    if type_name not in _KNOWN_PROP_TYPES:
        raise _UAssetParseError(f"unknown property type: {type_name}")

    if off + 8 > len(buf):
        raise _UAssetParseError("size/index truncated")
    size, array_index = struct.unpack_from("<ii", buf, off)
    off += 8
    if size < 0 or size > MAX_PROP_SIZE:
        raise _UAssetParseError(f"unreasonable size: {size}")

    tag: dict = {"name": name, "type": type_name, "size": size,
                 "array_index": array_index}

    if type_name == "StructProperty":
        struct_name, off = _read_fname(buf, off, names)
        tag["struct_name"] = struct_name
        if off + 16 > len(buf):
            raise _UAssetParseError("struct guid truncated")
        off += 16
    elif type_name == "BoolProperty":
        if off + 1 > len(buf):
            raise _UAssetParseError("bool truncated")
        tag["bool_value"] = buf[off] != 0
        off += 1
    elif type_name in ("ByteProperty", "EnumProperty"):
        enum_name, off = _read_fname(buf, off, names)
        tag["enum_name"] = enum_name
    elif type_name in ("ArrayProperty", "SetProperty"):
        inner_type, off = _read_fname(buf, off, names)
        tag["inner_type"] = inner_type
    elif type_name == "MapProperty":
        key_type, off = _read_fname(buf, off, names)
        val_type, off = _read_fname(buf, off, names)
        tag["key_type"] = key_type
        tag["value_type"] = val_type

    if off + 1 > len(buf):
        raise _UAssetParseError("hasguid truncated")
    has_guid = buf[off]
    off += 1
    if has_guid:
        if off + 16 > len(buf):
            raise _UAssetParseError("propguid truncated")
        off += 16

    value_off = off
    value_end = value_off + size
    if value_end > len(buf):
        raise _UAssetParseError("value truncated")
    return tag, value_off, value_end


def _fmt_num(v) -> str:
    if isinstance(v, float) and v == int(v) and abs(v) < 1e15:
        return str(int(v))
    return str(v)


def _digest(data: bytes) -> str:
    """풀어 보이지 못하는 값의 짧은 표지 — 바이트 수가 같은 변경도 다른 글자로 보이게 한다."""
    return "#" + hashlib.sha1(data).hexdigest()[:6]


def _text_content(raw: bytes, names) -> bytes | None:
    """FText 바이트에서 파일마다 달라지는 것을 걷어 낸 내용. 모르는 종류면 None.

    문자열표를 가리키는 글자는 표 이름이 이름 테이블 **번호**로 들어 있어, 이름이 하나 늘기만 해도
    같은 글자의 바이트가 달라진다 — 번호를 이름으로 푼다(FName 은 대소문자를 가리지 않는다).
    그 밖의 종류(서식 · 날짜 …)는 안에 이름 번호가 있을 수 있어 표지를 붙이지 않는다.
    """
    if len(raw) < 5:
        return None
    flags, kind = struct.unpack_from("<Ib", raw, 0)
    head = struct.pack("<Ib", flags & TEXT_CULTURE_INVARIANT, kind)
    if kind in (TEXT_NONE, TEXT_BASE):
        return head + raw[5:]
    if kind == TEXT_STRING_TABLE:
        table, key_off = _read_fname(raw, 5, names)
        return head + table.lower().encode("utf-8", "replace") + b"\0" + raw[key_off:]
    return None


def _read_text_value(buf, off, end, names) -> str:
    """TextProperty → `text(21B #a1b2c3)`. 같은 글자면 어느 파일에서 읽어도 같은 표기다."""
    try:
        content = _text_content(buf[off:end], names)
    except Exception:
        content = None
    if content is None:
        return f"text({end - off}B)"
    return f"text({end - off}B {_digest(content)})"


def _read_struct_property(buf, off, end, tag, names) -> str:
    """StructProperty 값. 태그 없이 쓰인 엔진 struct 는 이름과 크기로 가려 크기와 내용 표지로 보인다.
    목록에 없는 struct 는 태그로 풀고, 끝까지 풀리지 않으면 내용 표지를 붙인다(_read_struct_value)."""
    name, size = tag.get("struct_name"), end - off
    if size in _RAW_STRUCT_SIZES.get(name, ()):
        return "{" + f"{size}B {_digest(buf[off:end])}" + "}"
    if name == "GameplayTagContainer":
        # 태그 없이 개수 + 이름 번호만 쓴다. 번호로 표지를 만들면 저장할 때마다 달라진다.
        return _read_array_value(buf, off, end, {"inner_type": "NameProperty"}, names)
    if name in ("SoftObjectPath", "SoftClassPath"):
        try:
            path, cur = _read_soft_path(buf, off, names)
        except Exception:
            return f"soft({size}B)"
        if cur == end:
            return path
    return _read_struct_value(buf, off, end, names)


def _read_tagged_props(buf, off, end, names) -> tuple[list[str], int, bool]:
    """TaggedProperties 시퀀스 → (['이름=값', …], 다음 offset, 'None' 종료자까지 읽었나)."""
    parts = []
    cur = off
    for _ in range(STRUCT_PROP_SAFETY_LIMIT):
        if cur >= end:
            break
        try:
            tag, vo, ve = _read_property_tag(buf, cur, names)
        except Exception:
            break
        if tag is None:
            return parts, vo, vo <= end
        if ve > end:
            break
        key = _prop_key(tag)
        parts.append(f"{key.lower() if getattr(names, 'fold', False) else key}="
                     f"{_read_property_value(buf, vo, ve, tag, names)}")
        cur = ve
    return parts, cur, False


def _prop_key(tag: dict) -> str:
    """프로퍼티 이름. C 배열(`int32 Cost[3]`)은 같은 이름의 태그가 번호만 달리 이어진다 — 뒤 번호를 구분한다."""
    return f"{tag['name']}[{tag['array_index']}]" if tag["array_index"] else tag["name"]


def _read_struct_value(buf, off, end, names) -> str:
    """중첩 struct = TaggedProperties 시퀀스. {k=v, k=v} 표기. 풀지 못한 나머지는 내용 표지로 보인다."""
    raw = buf[off:end]
    if raw in (b"", b"\0" * 8):    # 0 여덟 개는 이름 0번 — 그 이름이 'None' 인 파일에서만 풀린다
        return "{}"
    parts, cur, done = _read_tagged_props(buf, off, end, names)
    if not done or cur != end:
        if not parts:
            return "{" + f"{len(raw)}B {_digest(raw)}" + "}"
        parts.append(f"… {_digest(buf[cur:end])}")
    return "{" + ", ".join(parts) + "}"


def _fstring_end(buf, off, end) -> int:
    """FString 의 끝 offset. 길이가 범위를 벗어나면 예외(_read_fstring 은 빈 글자로 넘어간다)."""
    (n,) = struct.unpack_from("<i", buf, off)
    cur = off + 4 + (n if n >= 0 else -n * 2)
    if cur > end:
        raise _UAssetParseError("fstring out of range")
    return cur


def _text_end(buf, off, end) -> int:
    """FText 의 끝 offset — 배열 · 맵 안에서는 크기가 적혀 있지 않다. 모르는 종류면 예외."""
    kind = struct.unpack_from("<b", buf, off + 4)[0]
    cur = off + 5
    if kind == TEXT_NONE:
        has_string = struct.unpack_from("<i", buf, cur)[0]
        return _fstring_end(buf, cur + 4, end) if has_string else cur + 4
    if kind == TEXT_BASE:
        for _ in range(3):
            cur = _fstring_end(buf, cur, end)
        return cur
    if kind == TEXT_STRING_TABLE:
        return _fstring_end(buf, cur + 8, end)
    raise _UAssetParseError(f"unknown text history: {kind}")


def _read_element(buf, off, end, typ, names, enum_byte=False) -> tuple[str, int]:
    """배열 · 셋 · 맵 안에 태그 없이 이어지는 값 하나 → (표기, 다음 offset). 풀 수 없으면 예외.

    enum_byte: ByteProperty 가 열거형이면 1바이트가 아니라 이름(8바이트)으로 쓰인다."""
    code = _SCALAR_CODES.get(typ)
    if code:
        v = struct.unpack_from("<" + code, buf, off)[0]
        text, cur = (_fmt_num(v) if code in "fd" else str(v)), off + struct.calcsize(code)
    elif typ in ("NameProperty", "EnumProperty") or (typ == "ByteProperty" and enum_byte):
        text, cur = _read_name_value(buf, off, names)
    elif typ == "ByteProperty":
        text, cur = str(buf[off]), off + 1
    elif typ == "BoolProperty":
        text, cur = bool_to_str(buf[off]), off + 1
    elif typ == "StrProperty":
        cur = _fstring_end(buf, off, end)
        text = _read_fstring(buf, off)[0]
    elif typ == "TextProperty":
        cur = _text_end(buf, off, end)
        text = _read_text_value(buf, off, cur, names)
    elif typ == "ObjectProperty":
        text, cur = _fmt_object(struct.unpack_from("<i", buf, off)[0], names), off + 4
    elif typ == "SoftObjectProperty":
        text, cur = _read_soft_path(buf, off, names)
    elif typ == "StructProperty":
        parts, cur, done = _read_tagged_props(buf, off, end, names)
        if not done:
            raise _UAssetParseError("struct element not terminated")
        text = "{" + ", ".join(parts) + "}"
    else:
        raise _UAssetParseError(f"unknown element type: {typ}")
    if cur > end:
        raise _UAssetParseError("element out of range")
    return text, cur


def _read_elements(buf, off, end, typ, count, names, enum_byte=False) -> tuple[list[str], int]:
    """같은 타입의 값 count 개 → ([표기, …], 다음 offset). 중간에 막히면 거기까지."""
    code = _SCALAR_CODES.get(typ)
    if typ == "ByteProperty" and not enum_byte:
        code = "B"
    if code:                                        # 숫자 배열은 한 번에 푼다
        count = min(count, (end - off) // struct.calcsize(code))
        vals = struct.unpack_from(f"<{count}{code}", buf, off)
        try:
            return ([_fmt_num(v) for v in vals] if code in "fd" else [str(v) for v in vals],
                    off + count * struct.calcsize(code))
        except (ValueError, OverflowError):         # NaN · 무한대
            return [str(v) for v in vals], off + count * struct.calcsize(code)
    items: list[str] = []
    cur = off
    for _ in range(count):
        try:
            text, cur = _read_element(buf, cur, end, typ, names, enum_byte)
        except Exception:
            break
        items.append(text)
    return items, cur


def _read_struct_elements(buf, off, end, count, names) -> tuple[list[str], int]:
    """struct 배열의 본문 — 원소의 struct 이름을 적은 태그 하나 뒤에 원소들이 이어진다."""
    tag, cur, ve = _read_property_tag(buf, off, names)
    if tag is None or tag["type"] != "StructProperty" or ve != end:
        raise _UAssetParseError("array inner tag mismatch")
    name = tag["struct_name"]
    size = (end - cur) // count
    if size in _RAW_STRUCT_SIZES.get(name, ()) and size * count == end - cur:
        return [_digest(buf[i:i + size]) for i in range(cur, end, size)], end
    if name in ("SoftObjectPath", "SoftClassPath"):
        return _read_elements(buf, cur, end, "SoftObjectProperty", count, names)
    return _read_elements(buf, cur, end, "StructProperty", count, names)


def _read_array_value(buf, off, end, tag, names) -> str:
    """ArrayProperty/SetProperty 본문. 앞의 몇 개만 보이고, 다 보이지 않으면 전체 내용의 표지를 붙인다.

    표지는 이름 · 경로로 푼 값으로 만든다 — 바이트에는 저장할 때마다 달라지는 번호가 들어 있다.
    끝까지 풀지 못한 때만 남은 바이트로 만든다."""
    try:
        inner = tag.get("inner_type", "")
        cur = off
        removed: list[str] = []
        if tag.get("type") == "SetProperty":        # 기본값에서 뺄 원소가 먼저 온다
            n_removed = struct.unpack_from("<i", buf, cur)[0]
            removed, cur = _read_elements(buf, cur + 4, end, inner, n_removed, _folded(names))
            if len(removed) != n_removed:
                raise _UAssetParseError("set removals not decoded")
        count = struct.unpack_from("<i", buf, cur)[0]
        cur += 4
        if count < 0 or count > MAX_ARRAY_COUNT or cur > end:
            raise _UAssetParseError(f"unreasonable count: {count}")
        structs = inner == "StructProperty"
        items: list[str] = []
        if structs and tag.get("type") != "SetProperty":
            try:
                if count:
                    items, cur = _read_struct_elements(buf, cur, end, count, _folded(names))
                else:
                    cur = end                       # 빈 배열에도 원소 태그가 남는다
            except Exception:
                items = []                          # 남은 바이트 전체로 표지를 만든다
        else:
            # 배열 태그에는 열거형 이름이 없다 — 원소가 8바이트면 이름으로 쓴 열거형이다.
            items, cur = _read_elements(buf, cur, end, inner, count,
                                        _folded(names) if structs else names,
                                        enum_byte=count > 0 and end - cur == count * 8)
        content = items + ["- " + r for r in removed]
        if inner in _NAME_TYPES:
            content = [c.lower() for c in content]
        if cur != end:
            content.append(_digest(buf[cur:end]))
        if structs:
            mark = " " + _digest("\0".join(content).encode("utf-8", "replace")) if content else ""
            return f"[{count} structs{mark}]"
        shown = items[:ARRAY_PREVIEW_ITEMS]
        # 빈 글자나 ', ' 가 든 글자는 이어 붙이면 개수가 다른 배열과 같은 글자가 된다.
        vague = inner == "StrProperty" and any(not s or ", " in s for s in shown)
        text = ", ".join(shown)
        if len(content) != len(shown) or len(shown) != count:
            text += ", …" if shown else "…"
            vague = True
        if vague:
            text += " " + _digest("\0".join(content).encode("utf-8", "replace"))
        return f"[{text}]"
    except Exception:
        return f"array:{end-off}B {_digest(buf[off:end])}"


def _read_map_value(buf, off, end, tag, names) -> str:
    """MapProperty 본문 = 기본값에서 뺄 키들 + 키 · 값 쌍들. 개수와 전체 내용의 표지를 보인다."""
    key_type, val_type = tag.get("key_type", ""), tag.get("value_type", "")
    names = _folded(names)                          # 칸에는 개수와 표지만 보인다
    count = None
    # ByteProperty 가 열거형인지는 태그에 없다 — 끝이 맞아떨어지는 쪽이 맞다.
    for enum_byte in ((False, True) if "ByteProperty" in (key_type, val_type) else (False,)):
        try:
            n_removed = struct.unpack_from("<i", buf, off)[0]
            removed, cur = _read_elements(buf, off + 4, end, key_type, n_removed, names, enum_byte)
            if len(removed) != n_removed:
                continue
            n = struct.unpack_from("<i", buf, cur)[0]
            cur += 4
            if n < 0 or n > MAX_ARRAY_COUNT or cur > end:
                continue
            count = n
            content = ["- " + r for r in removed]
            for _ in range(n):
                k, cur = _read_element(buf, cur, end, key_type, names, enum_byte)
                v, cur = _read_element(buf, cur, end, val_type, names, enum_byte)
                content += (k, v)
            if cur == end:
                mark = " " + _digest("\0".join(content).encode("utf-8", "replace")) if content else ""
                return f"map(count={n}{mark})"
        except Exception:
            continue
    raw = _digest(buf[off:end])
    return f"map:{end-off}B {raw}" if count is None else f"map(count={count} {raw})"


def _read_property_value(buf, value_off, value_end, tag, names) -> str:
    """tag 타입별로 값 디코드. 실패 시 hex: 폴백."""
    t = tag["type"]
    try:
        if t == "IntProperty":
            return str(struct.unpack_from("<i", buf, value_off)[0])
        if t == "Int8Property":
            return str(struct.unpack_from("<b", buf, value_off)[0])
        if t == "Int16Property":
            return str(struct.unpack_from("<h", buf, value_off)[0])
        if t == "Int64Property":
            return str(struct.unpack_from("<q", buf, value_off)[0])
        if t == "UInt16Property":
            return str(struct.unpack_from("<H", buf, value_off)[0])
        if t == "UInt32Property":
            return str(struct.unpack_from("<I", buf, value_off)[0])
        if t == "UInt64Property":
            return str(struct.unpack_from("<Q", buf, value_off)[0])
        if t == "FloatProperty":
            return _fmt_num(struct.unpack_from("<f", buf, value_off)[0])
        if t == "DoubleProperty":
            return _fmt_num(struct.unpack_from("<d", buf, value_off)[0])
        if t == "BoolProperty":
            return bool_to_str(tag.get("bool_value"))
        if t == "ByteProperty":
            if tag.get("enum_name") and tag["enum_name"] != "None":
                name, _ = _read_name_value(buf, value_off, names)
                return name
            return str(buf[value_off])
        if t == "EnumProperty":
            name, _ = _read_name_value(buf, value_off, names)
            return name
        if t == "NameProperty":
            name, _ = _read_name_value(buf, value_off, names)
            return name
        if t == "StrProperty":
            s, _ = _read_fstring(buf, value_off)
            return s
        if t == "TextProperty":
            return _read_text_value(buf, value_off, value_end, names)
        if t == "ObjectProperty":
            return _fmt_object(struct.unpack_from("<i", buf, value_off)[0], names)
        if t == "SoftObjectProperty":
            try:
                return _read_soft_path(buf, value_off, names)[0]
            except Exception:
                return f"soft({value_end - value_off}B)"
        if t == "StructProperty":
            return _read_struct_property(buf, value_off, value_end, tag, names)
        if t in ("ArrayProperty", "SetProperty"):
            return _read_array_value(buf, value_off, value_end, tag, names)
        if t == "MapProperty":
            return _read_map_value(buf, value_off, value_end, tag, names)
    except Exception:
        pass
    raw = buf[value_off:value_end]
    more = f"… {_digest(raw)}" if len(raw) > HEX_PREVIEW_BYTES else ""
    return f"hex:{raw[:HEX_PREVIEW_BYTES].hex()}{more}"


def _row_name_is_valid(name: str) -> bool:
    """RowName이 정상 키 형태인가. 패키지 경로/Property 타입명/None은 거부."""
    if not name or name == "None":
        return False
    if name.startswith("/") or name.endswith("Property"):
        return False
    return True


def _try_count_rows(
    buf: bytes, row_map_off: int, num_rows: int, names: list[str], cap: int,
) -> int:
    """후보 위치에서 실제로 몇 row를 안전하게 디코드할 수 있는지 카운트.
    cap 만큼만 시도해 빠르게 비교."""
    cur = row_map_off
    n_buf = len(buf)
    decoded = 0
    target = min(num_rows, cap)
    for _ in range(target):
        if cur + 8 > n_buf:
            break
        try:
            key, cur = _read_fname(buf, cur, names)
        except Exception:
            break
        if not _row_name_is_valid(key):
            break
        safety = 0
        ok = True
        while safety < ROW_PROP_SAFETY_LIMIT:
            safety += 1
            try:
                tag, vo, ve = _read_property_tag(buf, cur, names)
            except Exception:
                ok = False
                break
            if tag is None:
                cur = vo
                break
            cur = ve
        if not ok:
            break
        decoded += 1
    return decoded


def _find_row_map_start(
    buf: bytes, scan_from: int, names: list[str],
) -> tuple[int, int] | None:
    """Export 데이터 영역에서 RowMap 시작점 탐색.
    검증: int32 NumRows + FName RowName(키 형태) + 첫 PropertyTag 정상 +
          후보 위치에서 실제 row 디코드 카운트 산정.
    가장 많이 디코드되는 후보 채택.
    반환: (row_map_offset = NumRows 직후 = 첫 RowName 시작, num_rows) | None
    """
    n_buf = len(buf)
    name_count = len(names)
    if scan_from < 0:
        scan_from = 0
    if scan_from >= n_buf - 24:
        return None

    best: tuple[int, int, int] | None = None  # (off, num_rows, score)
    pos = scan_from
    end = n_buf - 24
    while pos < end:
        num_rows, name_idx, name_num = struct.unpack_from("<iii", buf, pos)
        if 1 <= num_rows <= MAX_ROWS and 0 <= name_idx < name_count and 0 <= name_num <= MAX_FNAME_NUMBER:
            row_name = names[name_idx]
            if _row_name_is_valid(row_name):
                try:
                    tag, _, _ = _read_property_tag(buf, pos + 12, names)
                    if tag is not None and tag.get("type") in _KNOWN_PROP_TYPES \
                            and 0 < tag.get("size", 0) <= MAX_ROW_PROP_SIZE:
                        cap = min(num_rows, ROW_SCORE_CAP)
                        score = _try_count_rows(buf, pos + 4, num_rows, names, cap)
                        if score >= max(1, cap // 2):
                            if best is None or score > best[2]:
                                best = (pos + 4, num_rows, score)
                                if score >= cap:
                                    return best[0], best[1]
                except Exception:
                    pass
        pos += 1
    if best is not None:
        return best[0], best[1]
    return None


def _parse_row_map(
    buf: bytes, row_map_off: int, num_rows: int, names: list[str],
) -> tuple[list[str], list[dict], str, int]:
    """RowMap 전체 파싱 → (행 이름, 행 값, 읽지 못한 나머지의 표기, 끝 offset). 다 읽었으면 표기는 빈 글자.

    중간에 막히면 그 뒤 행을 버리게 되므로, 막힌 행부터의 바이트로 만든 표지를 함께 돌려준다."""
    row_keys: list[str] = []
    rows: list[dict[str, str]] = []
    cur = row_map_off
    row_failed = False

    for _ in range(num_rows):
        row_off = cur
        row_failed = True
        try:
            key, cur = _read_fname(buf, cur, names)
        except Exception:
            break
        row_props: dict[str, str] = {}
        safety = 0
        while safety < ROW_PROP_SAFETY_LIMIT:
            safety += 1
            try:
                tag, vo, ve = _read_property_tag(buf, cur, names)
            except Exception:
                break
            if tag is None:
                cur = vo
                row_failed = False
                break
            try:
                val = _read_property_value(buf, vo, ve, tag, names)
            except Exception:
                val = ""
            row_props[_prop_key(tag) if tag["array_index"] else tag["name"]] = val
            cur = ve
        row_keys.append(key)
        rows.append(row_props)
        if row_failed:
            break

    if not row_keys:
        raise _UAssetParseError("no rows decoded")
    if row_failed:
        done = len(row_keys) - (row_off < cur)      # 이름만 읽고 막힌 행도 덜 읽은 것이다
        return row_keys, rows, f"{num_rows - done}행 {_digest(buf[row_off:])}", cur
    return row_keys, rows, "", cur


def _parse_exported_rows(buf: bytes, exports, names: list[str]):
    """익스포트의 형식대로 RowMap 을 찾아 읽는다 → _parse_row_map 과 같은 값, 없으면 None.

    DataTable 본문 = 오브젝트 속성들 + GUID 표시(int32) + 행 수 + 행들. 행을 다 읽은 자리가 본문의 끝과
    정확히 맞을 때만 받는다. 바이트를 훑어 찾는 방식(_find_row_map_start)은 첫 행 이름의 번호가 크거나
    첫 열이 bool 인 표에서 시작점을 놓치고, 표 한가운데를 행 하나짜리 표로 읽었다."""
    for lo, hi in exports:
        try:
            cur = lo
            for _ in range(ROW_PROP_SAFETY_LIMIT):
                tag, vo, cur = _read_property_tag(buf, cur, names)
                if tag is None:
                    break
            else:
                continue
            has_guid = struct.unpack_from("<i", buf, vo)[0]
            cur = vo + (20 if has_guid else 4)
            num_rows = struct.unpack_from("<i", buf, cur)[0]
            if has_guid not in (0, 1) or not 1 <= num_rows <= MAX_ROWS:
                continue
            res = _parse_row_map(buf, cur + 4, num_rows, names)
            if not res[2] and res[3] == hi:
                return res
        except Exception:
            continue
    return None


def _build_datatable_matrix(
    row_keys: list[str], rows: list[dict[str, str]], unread: str = "",
) -> list[list[str]]:
    """헤더=['RowName'] + 컬럼 합집합(첫 등장 순서 보존). 읽지 못한 행이 있으면 끝에 한 행으로 알린다."""
    cols: list[str] = []
    seen: set[str] = set()
    for r in rows:
        for k in r.keys():
            if k not in seen:
                seen.add(k)
                cols.append(k)
    matrix: list[list[str]] = [["RowName"] + cols]
    for key, props in zip(row_keys, rows):
        matrix.append([key] + [props.get(c, "") for c in cols])
    if unread:
        matrix[0].append(UNREAD_COL)
        for row in matrix[1:]:
            row.append("")
        matrix.append([UNREAD_ROW] + [""] * len(cols) + [unread])
    return matrix


def _load_uasset_fallback_matrix(buf: bytes) -> list[list[str]]:
    """본격 파싱 실패 시 [field, value] 헤더 + NameTable 덤프.

    속성 값은 풀지 못하므로 파일 전체의 해시를 함께 둔다 — 없으면 이름표와 크기가 같은 변경이 '같음' 이 된다."""
    matrix: list[list[str]] = [
        ["field", "value"],
        ["notice", "이 파일의 내용은 표시할 수 없습니다. 내용이 바뀌었는지는 content_sha1 값으로 확인하세요."],
        ["content_sha1", hashlib.sha1(buf).hexdigest()],
    ]

    if len(buf) < 8:
        matrix.append(["error", "파일이 너무 짧습니다"])
        return matrix

    (magic,) = struct.unpack_from("<I", buf, 0)
    matrix.append(["magic", f"0x{magic:08X}"])
    if magic != _UASSET_MAGIC:
        matrix.append(["error", "UE 패키지 시그니처가 아닙니다"])
        return matrix

    (legacy,) = struct.unpack_from("<i", buf, 4)
    matrix.append(["legacy_file_version", str(legacy)])

    try:
        names, name_offset, _ = _scan_name_table(buf)
    except _UAssetParseError:
        names, name_offset = [], 0

    matrix.append(["name_count", str(len(names))])
    matrix.append(["name_offset", f"0x{name_offset:08X}" if name_offset else "0"])
    matrix.append(["file_size", str(len(buf))])

    if names:
        matrix.append(["--- name_table ---", ""])
        for i, s in enumerate(names):
            matrix.append([f"name[{i}]", s])
    else:
        matrix.append(["warning", "이름 테이블을 해석할 수 없어 헤더만 표시합니다"])
    return matrix


def load_uasset_as_matrix(path: str) -> list[list[str]]:
    """UE5 DataTable .uasset → RowName + RowStruct 프로퍼티 매트릭스.
    본격 파싱 흐름:
      1) magic 검증
      2) NameTable 디코드 (hash 길이 자동 판별)
      3) RowMap 시작점 탐지 — 익스포트 테이블의 형식대로, 안 되면 Export 영역을 훑어서
      4) RowMap 파싱 (row 단위 안전망)
      5) 컬럼 합집합으로 매트릭스 빌드
    어느 단계든 실패하면 기존 [field/value] 헤더 덤프 폴백 — 앱 크래시 방지. 폴백은 파일 전체의 해시를,
    일부 행만 읽은 표는 나머지의 표지를 담아 읽지 못한 변경도 드러나게 한다.
    """
    with open(path, "rb") as f:
        buf = f.read()

    if len(buf) < 8:
        return _load_uasset_fallback_matrix(buf)
    (magic,) = struct.unpack_from("<I", buf, 0)
    if magic != _UASSET_MAGIC:
        return _load_uasset_fallback_matrix(buf)

    try:
        names, _, name_end = _scan_name_table(buf)
        summary = _parse_package_summary(buf)
        names = _attach_soft_paths(buf, names, summary)
        res = _parse_exported_rows(buf, summary["exports"], names) if summary else None
        if res is not None:
            return _build_datatable_matrix(*res[:2])
        scan_from = summary["total_header_size"] if summary else name_end
        hit = _find_row_map_start(buf, scan_from, names)
        if hit is None:
            raise _UAssetParseError("row map not found")
        row_map_off, num_rows = hit
        row_keys, rows, unread, end = _parse_row_map(buf, row_map_off, num_rows, names)
        for lo, hi in (summary["exports"] if summary and not unread else ()):
            # 행을 다 읽었는데 표의 본문이 남았다 — 시작점을 잘못 찾았거나 모르는 데이터가 이어진다.
            if lo <= row_map_off < hi and end != hi:
                unread = f"{hi - lo}B {_digest(buf[lo:hi])}"
        return _build_datatable_matrix(row_keys, rows, unread)
    except Exception:
        # 본격 파싱 실패 → [field/value] 폴백 덤프. 파서 개선/원인 파악용 로그.
        log.warning("uasset 본격 파싱 실패, 폴백 매트릭스 사용: %s", path, exc_info=True)
        return _load_uasset_fallback_matrix(buf)
