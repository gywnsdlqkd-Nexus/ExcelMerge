"""파일 로더 — xlsx/json 로딩과 확장자 디스패처 (excel_diff_merge.py에서 분리).

값(계산값)만 로드한다. 수식 원문은 UI에서 더 이상 표시하지 않으므로(v163~ 값 전용)
수식 파싱/평가 경로는 제거됐고, 병합도 계산값을 기록한다(값 붙여넣기).
"""
import codecs
import io
import os
import re
import csv
import json
import math
import html
import zlib
import zipfile
import threading
import contextlib
from collections import OrderedDict
from itertools import chain

from . import cell_scan, ooxml
from .constants import (ErrorText, bool_to_str, KIND_ARRAY, KIND_BOOL, KIND_NULL, KIND_NUMBER, KIND_OBJECT,
                        KIND_TEXT)
from .file_errors import explained
from .uasset_parser import load_uasset_as_matrix
from .logutil import log


_EXCEL_EXTS = {".xlsx", ".xls", ".xlsm", ".xlsb"}
_CSV_EXTS = {".csv", ".tsv"}
_SUPPORTED_EXTS = _EXCEL_EXTS | _CSV_EXTS | {".json", ".uasset"}

# 공개 별칭 — 폴더 비교(folder_compare) 등 외부 모듈이 비교 대상 파일을
# 선별할 때 쓰는 단일 진실 소스. 내부 판별은 계속 _EXCEL_EXTS/_SUPPORTED_EXTS 사용.
EXCEL_EXTS = _EXCEL_EXTS
# 병합 결과를 쓸 수 있는 형식 — 저장기는 xlsx/xlsm 의 XML 만 고친다. .xls(BIFF)·.xlsb(이진)는 비교만 한다.
SAVABLE_EXTS = {".xlsx", ".xlsm"}
SUPPORTED_EXTS = _SUPPORTED_EXTS

_calamine_mod = None   # False = import 실패(미설치), None = 미시도
_orjson_mod = None     # 동일 규약 — 빠른 JSON 파서(선택)


def _get_calamine():
    """python-calamine(Rust) 지연 import. 미설치/실패 시 None 반환(openpyxl 폴백)."""
    global _calamine_mod
    if _calamine_mod is None:
        try:
            import python_calamine as _c
            _calamine_mod = _c
        except Exception:
            _calamine_mod = False
    return _calamine_mod or None


def _get_orjson():
    """orjson(Rust) 지연 import. 미설치/실패 시 None 반환(표준 json 폴백)."""
    global _orjson_mod
    if _orjson_mod is None:
        try:
            import orjson as _o
            _orjson_mod = _o
        except Exception:
            _orjson_mod = False
    return _orjson_mod or None


# 값 매트릭스 캐시 — (abspath, mtime, sheet_name) 키. mtime 변경(저장 등) 시 자동 무효화.
# SheetDiffWorker·_run_compare·미리보기→비교·시트 재클릭이 같은 시트를 중복 로드하는 것을 막는다.
# 대형 매트릭스가 상주하므로 maxsize로 메모리를 억제(필요 시 조정). 결과는 읽기 전용으로만
# 소비되므로(compute_diff/populate 모두 미변형) 동일 객체 공유가 안전하다.
# LoadWorker가 A/B를 두 스레드로 동시 로드하므로 캐시 접근은 락으로 보호한다(로드 자체는 락 밖).
_VALUES_CACHE_MAX = 6
# 항목 = (매트릭스, 출처). 출처는 "py"(파이썬 경로: calamine→openpyxl) 또는 "native"(네이티브
# 로더 B). 저장 검증은 "py" 항목만 쓴다(읽기 설계 v2 6.3, 7.4).
PROV_PY = "py"
PROV_NATIVE = "native"
_values_cache: "OrderedDict[tuple, tuple]" = OrderedDict()
_values_cache_lock = threading.Lock()
# 진행 중(in-flight) 로드 — 같은 (path, sheet)를 여러 스레드가 동시에 요청하면(미리보기 +
# 비교 + SheetDiffWorker가 겹침) 한 번만 로드하고 나머지는 그 결과를 기다린다. 이게 없으면
# 동시 요청들이 모두 캐시를 놓쳐 대형 시트를 중복 로드하고, 문자열화(_cell_to_str)가 GIL을
# 잡아 직렬화되며 크게 느려진다(실측: 오픈 시 4중 로드로 ~5s).
_values_loading: "dict[tuple, threading.Event]" = {}


def _values_cache_key(path: str, sheet_name):
    try:
        mtime = os.path.getmtime(path)
    except OSError:
        mtime = None
    return (os.path.abspath(path), mtime, sheet_name)


# 비교가 끝날 때까지 로드 시작을 기억해 중간에 LRU에서 빠진 값도 감지한다.
_comparisons = {}
_verifier_reads = {}


@contextlib.contextmanager
def watch_sheet_loads(paths, names, *, whole_book):
    # 한 폴더 비교는 모든 시트가 같은 판정을 무효화하고, 탭 비교는 해당 시트만 무효화한다.
    paths = {os.path.abspath(path) for path in paths if path}
    operands = {(path, name): None if whole_book else name for path in paths for name in names}
    reasons = {}

    def versions():
        return {path: _values_cache_key(path, None)[1] for path in paths}

    initial = versions()

    def inspect(current):
        for (path, name), group in operands.items():
            key = path, current[path], name
            if key in _values_loading or key in _verifier_reads:
                reasons[group] = "in_flight"
            elif key in _values_cache:
                reasons.setdefault(group, "cached")

    token = object()
    with _values_cache_lock:
        inspect(initial)
        for operand, group in operands.items():
            _comparisons.setdefault(operand, {})[token] = reasons, group
    try:
        def reason(name, *, opened=False):
            # 등록과 열기 사이 파일의 수정 시각이 바뀌면 현재 키의 기존 값도 확인한다.
            current = versions() if opened else initial
            with _values_cache_lock:
                if current != initial:
                    inspect(current)
                return reasons.get(None if whole_book else name)
        yield reason
    finally:
        with _values_cache_lock:
            for key in operands:
                del _comparisons[key][token]
                if not _comparisons[key]:
                    del _comparisons[key]


def _load_started(key):
    for reasons, group in _comparisons.get((key[0], key[2]), {}).values():
        reasons[group] = "in_flight"


def clear_values_cache() -> None:
    """값 캐시 비우기(테스트/저장 후 강제 무효화용). 진행 중 로드는 건드리지 않는다."""
    with _values_cache_lock:
        _values_cache.clear()
        _uncached_cache.clear()
        _sheet_info_cache.clear()


# 파이썬 전용 읽기 문맥(읽기 설계 v2 6.3·7.4) — 스레드마다 따로. 이 안의 load_values_any 는
#   - 네이티브 로더를 부르지 않고,
#   - 출처가 "py" 인 캐시 항목만 쓰고,
#   - 진행 중 로드를 기다리지도 등록하지도 않으며(진행 중인 것이 네이티브일 수 있다),
#   - 원래 파이썬 경로로 읽은 결과를 열쇠가 비어 있을 때만 "py" 로 넣는다.
# 저장 검증(전·후 읽기)이 이 문맥에서 돈다.
_read_ctx = threading.local()


@contextlib.contextmanager
def python_only_reads():
    prev = getattr(_read_ctx, "py_only", False)
    _read_ctx.py_only = True
    try:
        yield
    finally:
        _read_ctx.py_only = prev


@contextlib.contextmanager
def python_cache_misses():
    """기존 값 캐시를 비교하는 동안 새 값만 파이썬으로 읽는다."""
    prev = getattr(_read_ctx, "python_misses", False)
    _read_ctx.python_misses = True
    try:
        yield
    finally:
        _read_ctx.python_misses = prev


def in_python_only_reads() -> bool:
    return bool(getattr(_read_ctx, "py_only", False))


def cached_values(path: str, sheet_name=None):
    """캐시에 있으면 (매트릭스, 출처), 없으면 None. LRU 순서는 바꾸지 않는다(엿보기 전용)."""
    key = _values_cache_key(path, sheet_name)
    with _values_cache_lock:
        return _values_cache.get(key)

# 시트 이름 목록 캐시 — (path, mtime) 키. mtime 변경 시 자동 무효화.
_sheet_names_cache: dict = {}

# 빈 <fill/> — openpyxl이 로드 시 거부(TypeError: expected ...Fill)하는 요소
_EMPTY_FILL_RE = re.compile(r"<fill\s*/>|<fill>\s*</fill>")


def _sanitize_xlsx_bytes(path: str) -> io.BytesIO:
    """styles.xml의 빈 <fill/>을 유효한 최소 형태로 치환한 zip 사본을 메모리로 반환.
    비-Excel 툴이 만든 파일에서 openpyxl이 fill 파싱에 실패하는 경우의 폴백.
    numFmt 등 나머지는 그대로라 날짜/숫자 파싱은 정상 유지된다."""
    buf = io.BytesIO()
    with zipfile.ZipFile(path) as zin, \
         zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/styles.xml":
                text = data.decode("utf-8", errors="replace")
                text = _EMPTY_FILL_RE.sub("<fill><patternFill/></fill>", text)
                data = text.encode("utf-8")
            zout.writestr(item, data)
    buf.seek(0)
    return buf


def _safe_close(wb):
    """워크북 close를 조용히 시도(이미 닫혔거나 close 미지원이어도 무시)."""
    try:
        wb.close()
    except Exception:
        pass


def _open_workbook(path: str, data_only: bool):
    """openpyxl 워크북 로드 — 빈 fill 등으로 스타일 파싱이 실패하면 styles.xml을
    정제한 사본으로 1회 재시도한다. 정상 파일은 예외 경로를 타지 않는다.

    **import 를 함수 안에 둔다.** 모듈 수준에 두면 프로그램을 켤 때마다 openpyxl 전체가
    딸려온다(실측 1.14초). 그런데 값 읽기의 주 경로는 calamine(Rust)이고 openpyxl 은
    폴백이라, 보통은 **한 번도 부르지 않는다.**

    저장하며 되읽는 임시 파일(a.xlsx.tmp_merge)은 openpyxl 이 확장자만 보고 거절한다 — 내용으로 넘긴다.
    """
    import openpyxl
    try:
        src = path
        if os.path.splitext(path)[1].lower() not in _EXCEL_EXTS:
            with open(path, "rb") as f:
                src = io.BytesIO(f.read())
        return openpyxl.load_workbook(src, read_only=True, data_only=data_only)
    except TypeError:
        return openpyxl.load_workbook(
            _sanitize_xlsx_bytes(path), read_only=True, data_only=data_only)


def _cell_to_str(v) -> str:
    """openpyxl 캐시값을 문자열로 변환 (정수형 float은 정수로).

    bool 은 파이썬 기본 str() 이 "True"/"False" 를 주는데, json/uasset 로더는 "true"/"false"
    를 쓴다. 그대로 두면 **같은 논리값인데도 xlsx↔json 비교에서 전부 '변경'으로 잡히는**
    거짓 차이가 생기므로 공용 정본(constants.bool_to_str)으로 통일한다.
    bool 은 int 의 서브클래스라 숫자 분기보다 먼저 처리해야 한다.
    """
    if v is None:
        return ""
    if isinstance(v, bool):
        return bool_to_str(v)
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v)


def _pick_worksheet(wb, sheet_name):
    """sheet_name 규칙으로 워크시트를 선택. 선택 불가 시 None 반환.
    - None → 첫 시트(worksheets[0], 하위 호환).
    - 이름이 워크북에 존재 → 해당 시트.
    - 이름이 지정됐으나 없음 → None (호출부가 빈 시트로 처리)."""
    if sheet_name is None:
        return wb.worksheets[0]
    if sheet_name in wb.sheetnames:
        return wb[sheet_name]
    return None


def _load_values_calamine(path, sheet_name=None) -> list[list[str]]:
    """calamine(Rust)로 캐시 계산값 시트를 읽는다 — openpyxl 대비 3~5×.
    sheet_name 규칙은 _pick_worksheet와 동일(None=첫 시트, 없으면 []).
    사용 불가/파싱 실패 시 예외를 던져 openpyxl 폴백을 유도한다.
    skip_empty_area=False 로 openpyxl과 좌표(선행 빈 행/열)를 일치시킨다.
    문자열화는 _cell_to_str로 통일해 openpyxl 경로와 동일한 표기를 보장한다.
    calamine 은 오류 칸을 빈 글자로 주므로 시트 XML 에서 오류 글자를 채운다(_fill_errors). 모르는 오류값
    (#CALC! …)이 있으면 파일을 읽지 못하므로, 그 값만 바꾼 사본으로 읽고 원래 글자를 채운다."""
    cal = _get_calamine()
    if cal is None:
        raise RuntimeError("calamine unavailable")
    try:
        rows = _calamine_rows(cal, path, sheet_name)
    except Exception:
        copy = _without_new_errors(path)
        if copy is None:
            raise
        rows = _calamine_rows(cal, copy, sheet_name)
    return _fill_errors(rows, path, sheet_name)


def _calamine_rows(cal, src, sheet_name) -> list[list[str]]:
    wb = cal.load_workbook(src)
    try:
        names = list(wb.sheet_names)
        if sheet_name is None:
            name = names[0] if names else None
        elif sheet_name in names:
            name = sheet_name
        else:
            return []
        if name is None:
            return []
        ws = wb.get_sheet_by_name(name)
        rows = ws.to_python(skip_empty_area=False)
        return [[_cell_to_str(v) for v in r] for r in rows]
    finally:
        _safe_close(wb)


def load_typed_rows(source, sheet_name=None) -> list:
    """시트의 값을 **원래 종류 그대로**(날짜 · 시각 · 기간 · 참거짓 · 숫자 · 글자) 읽는다 — .xls · .xlsb 를 .xlsx 로
    저장할 때 쓴다(value_types). source 는 경로나 파일 객체, 시트 규칙은 _load_values_calamine 과 같다."""
    cal = _get_calamine()
    if cal is None:
        raise RuntimeError("calamine unavailable")
    wb = cal.load_workbook(source)
    try:
        names = list(wb.sheet_names)
        name = sheet_name if sheet_name is not None else (names[0] if names else None)
        if name not in names:
            return []
        return wb.get_sheet_by_name(name).to_python(skip_empty_area=False)
    finally:
        _safe_close(wb)


# calamine 이 모르는 오류값(#CALC! · #SPILL! …) 칸 — 있으면 파일 전체를 읽지 못한다.
_ERROR_CELL_RE = re.compile(
    rb"""(<(?:[\w.-]+:)?c\b[^>]*?\bt=["']e["'][^>]*>(?:(?!</(?:[\w.-]+:)?c>).)*?<(?:[\w.-]+:)?v>)([^<]*)""", re.S)
_KNOWN_ERRORS = frozenset({b"#DIV/0!", b"#N/A", b"#NAME?", b"#NULL!", b"#NUM!", b"#REF!", b"#VALUE!"})


def _fill_errors(rows: list, path: str, sheet_name=None) -> list:
    """읽은 값(rows)의 오류 칸을 오류 글자(ErrorText)로 채운다. xlsx/xlsm 이 아니면(.xls · .xlsb) 그대로 둔다."""
    data = _sheet_xml(path, sheet_name)
    try:
        cells = cell_scan.error_cells(data) if data else ()
    except Exception:
        log.warning("오류 칸을 찾지 못했습니다: %s", path, exc_info=True)
        return rows
    for r, c, text in cells:
        if r < len(rows) and c < len(rows[r]):
            rows[r][c] = ErrorText(text)
    return rows


def _escaped_results(path: str, sheet_name=None) -> list:
    """글자 결과가 _x000D_ 꼴로 적힌 수식 칸 [(행, 열, 실제 글자)](cell_scan.escaped_results)."""
    data = _sheet_xml(path, sheet_name)
    try:
        return cell_scan.escaped_results(data) if data else []
    except Exception:
        log.warning("수식 결과의 글자를 풀지 못했습니다: %s", path, exc_info=True)
        return []


def _decode_results(rows: list, path: str, sheet_name=None) -> list:
    """Excel 은 수식 결과의 CR 등을 _x000D_ 로 적는데 읽는 도구(네이티브 · calamine · openpyxl)는 그대로 준다. 두면
    같은 글자가 변경으로 보이고, 병합하면 '_x000D_' 라는 글자가 저장된다. 그런 글자가 보일 때만 시트를 다시 본다."""
    if any(cell_scan.has_escape("\x00".join(r)) for r in rows):
        for r, c, text in _escaped_results(path, sheet_name):
            if r < len(rows) and c < len(rows[r]):
                rows[r][c] = text
    return rows


def has_escaped_results(path: str, sheet_name=None) -> bool:
    """네이티브 비교는 적힌 글자로 견준다 — 이런 칸이 있는 시트의 '다름' 은 값으로 다시 판정해야 한다."""
    return bool(path) and bool(_escaped_results(path, sheet_name))


# 통합문서의 시트 위치 — 시트마다 통합문서 목록을 다시 읽으면 시트가 수백 개인 파일의 폴더 비교가 몇 배 느려진다.
_SHEET_INFO_MAX = 64          # 폴더 비교는 여러 파일쌍을 동시에 읽는다
_sheet_info_cache: "OrderedDict[tuple, list]" = OrderedDict()


def _sheet_info(path: str, sheet_name=None, *, fresh: bool = False):
    """시트 XML 의 ZipInfo(sheet_name None 이면 첫 시트). xlsx/xlsm 모양이 아니거나 그 시트가 없으면 None."""
    st = os.stat(path)
    key = (os.path.abspath(path), st.st_mtime_ns, st.st_size)
    with _values_cache_lock:
        sheets = None if fresh else _sheet_info_cache.get(key)
        if sheets is not None:
            _sheet_info_cache.move_to_end(key)
    if sheets is None:
        try:
            with zipfile.ZipFile(path) as z:
                sheets = [(name, z.getinfo(part) if part else None) for name, part in ooxml.readable_sheets(z)]
        except (zipfile.BadZipFile, KeyError, ooxml.ET.ParseError):     # .xls · .xlsb 등
            sheets = []
        with _values_cache_lock:
            _sheet_info_cache[key] = sheets
            while len(_sheet_info_cache) > _SHEET_INFO_MAX:
                _sheet_info_cache.popitem(last=False)
    return next((info for name, info in sheets if sheet_name is None or name == sheet_name), None)


def _sheet_xml(path: str, sheet_name=None):
    """시트 XML 바이트. xlsx/xlsm 모양이 아니거나 그 시트가 없으면 None.

    그 시트의 압축된 바이트만 읽고 바로 닫는다 — 압축을 푸는 동안 열어 두면 그 사이의 저장이 파일을 바꿔 넣지
    못한다. 찾아 둔 위치가 파일과 맞지 않으면(그 사이에 바뀜) 한 번만 다시 찾는다."""
    for fresh in (False, True):
        try:
            info = _sheet_info(path, sheet_name, fresh=fresh)
            return _zip_member(path, info) if info is not None else None
        except OSError:
            return None
        except Exception:                   # 지원하지 않는 압축 등 — 값은 calamine 이 읽었다
            if fresh:
                log.warning("시트 XML 을 읽지 못했습니다: %s", path, exc_info=True)
    return None


def _zip_member(path: str, info: zipfile.ZipInfo) -> bytes:
    with open(path, "rb") as f:
        f.seek(info.header_offset)
        head = f.read(30)
        if head[:4] != b"PK\x03\x04":
            raise zipfile.BadZipFile("local header")
        f.seek(int.from_bytes(head[26:28], "little") + int.from_bytes(head[28:30], "little"), os.SEEK_CUR)
        data = f.read(info.compress_size)
    if info.compress_type == zipfile.ZIP_DEFLATED:
        data = zlib.decompress(data, -15, max(info.file_size, 1))
    elif info.compress_type != zipfile.ZIP_STORED:
        raise NotImplementedError("zip compression %d" % info.compress_type)
    if zlib.crc32(data) != info.CRC:
        raise zipfile.BadZipFile("CRC")
    return data


def _without_new_errors(path: str):
    """calamine 이 모르는 오류값을 #N/A 로 바꾼 사본(메모리). 바꿀 칸이 없으면 None."""
    changed = [False]

    def known(m):
        if m.group(2) in _KNOWN_ERRORS:
            return m.group(0)
        changed[0] = True
        return m.group(1) + b"#N/A"

    buf = io.BytesIO()
    try:
        zin = zipfile.ZipFile(path)
    except (OSError, zipfile.BadZipFile):
        return None
    with zin, zipfile.ZipFile(buf, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("xl/worksheets/") and item.filename.endswith(".xml"):
                data = _ERROR_CELL_RE.sub(known, data)
            zout.writestr(item.filename, data)
    buf.seek(0)
    return buf if changed[0] else None


def load_pairs_same_way(before_path: str, after_path: str, sheet_name=None):
    """저장 전 · 뒤 파일을 **같은 도구로** 읽은 (전, 뒤) 쌍들. 둘 다 calamine 이 읽는 파일이면 없다.

    calamine 이 못 읽는 파일은 openpyxl 이 대신 읽는데, 둘은 날짜를 다른 글자로 준다
    ('2026-01-01' ↔ '2026-01-01 00:00:00').
    """
    paths = (before_path, after_path)
    try:
        for p in paths:
            _load_values_calamine(p, sheet_name)
        return
    except Exception:
        pass
    try:
        pair = tuple(_decode_results(_load_values_pass_openpyxl(p, None, sheet_name), p, sheet_name) for p in paths)
    except Exception:
        log.debug("저장 전 · 뒤를 같은 도구로 읽지 못했습니다", exc_info=True)
        return
    yield pair


def _load_values_pass(path: str, progress=None, sheet_name=None) -> list[list[str]]:
    """캐시 계산값 시트 — calamine 우선, 실패 시 openpyxl 폴백."""
    try:
        vals = _load_values_calamine(path, sheet_name)
        if progress is not None:
            progress(len(vals), len(vals))
        return vals
    except Exception:
        # calamine 실패 → openpyxl 폴백(정상 흐름). 원인 파악용으로만 남긴다.
        log.debug("calamine 로드 실패, openpyxl 폴백: %s", path, exc_info=True)
        return _load_values_pass_openpyxl(path, progress, sheet_name)


def _load_values_pass_openpyxl(path: str, progress=None, sheet_name=None) -> list[list[str]]:
    """data_only=True 패스 — 캐시된 계산값 시트(openpyxl 폴백).
    progress(done_rows, total_rows_or_None)를 500행마다 호출한다."""
    wb = _open_workbook(path, data_only=True)
    try:
        ws = _pick_worksheet(wb, sheet_name)
        if ws is None:
            return []
        # read_only 모드의 max_row는 dimension 헤더에서 읽는다 — 없으면 None(불확정)
        total = ws.max_row
        values: list[list[str]] = []
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            values.append([_cell_to_str(v) for v in row])
            if progress is not None and (i + 1) % 500 == 0:
                progress(i + 1, total)
        if progress is not None:
            progress(len(values), total)
        return _fill_errors(values, path, sheet_name)
    finally:
        _safe_close(wb)


def _json_value_to_str(v) -> str:
    """JSON 스칼라/구조 값을 셀 값 문자열로 변환.
    - dict/list 등 비스칼라는 compact JSON 으로 직렬화 — 셀 한 칸에 들어가도록.
    - 문자열은 **그대로** 둔다. 예전엔 진짜 줄바꿈·탭을 두 글자 '\\n'·'\\t' 로 바꿔, 글자 '\\n' 을 쓴
      파일과 같은 값으로 보였고(변경 누락) 엑셀로 병합하면 그 두 글자가 저장됐다. 표에서 줄바꿈이
      보이게 하는 일은 그리기(widgets.DiffHighlightDelegate)가 한다.
    """
    if v is None:
        return ""
    if isinstance(v, bool):
        return bool_to_str(v)          # 정본은 constants — xlsx/uasset 과 표기 일치
    if isinstance(v, float) and not math.isfinite(v):
        return json.dumps(v)           # NaN · Infinity — 파이썬 · pandas 가 표준 밖 글자로 쓴다
    if isinstance(v, (int, float)):
        return _cell_to_str(v)
    if isinstance(v, str):
        return v
    return json.dumps(v, ensure_ascii=False)


_ABSENT = object()      # 레코드에 없는 항목 — 값으로는 빈 셀이지만 종류는 알 수 없다
_JSON_KINDS = {str: KIND_TEXT, bool: KIND_BOOL, int: KIND_NUMBER, float: KIND_NUMBER, type(None): KIND_NULL,
               dict: KIND_OBJECT, list: KIND_ARRAY}


def _json_kind(v) -> str:
    """_json_value_to_str 자리에 넣으면 같은 모양의 표에 값 대신 종류 이름이 담긴다(json_kinds)."""
    return _JSON_KINDS.get(type(v), "")


def _flatten_json(node, prefix: str = "", value=_json_value_to_str) -> list[tuple[str, str]]:
    """객체/배열을 점-경로 평탄화 — `[ (경로, 값문자열), ... ]`. 폴백 표기용."""
    rows: list[tuple[str, str]] = []
    if isinstance(node, dict):
        if not node:
            rows.append((prefix or "(empty object)", value(node)))
            return rows
        for k, v in node.items():
            key = f"{prefix}.{k}" if prefix else str(k)
            if isinstance(v, (dict, list)):
                rows.extend(_flatten_json(v, key, value))
            else:
                rows.append((key, value(v)))
    elif isinstance(node, list):
        if not node:
            rows.append((prefix or "(empty array)", value(node)))
            return rows
        for i, v in enumerate(node):
            key = f"{prefix}[{i}]" if prefix else f"[{i}]"
            if isinstance(v, (dict, list)):
                rows.extend(_flatten_json(v, key, value))
            else:
                rows.append((key, value(v)))
    else:
        rows.append((prefix or "(value)", value(node)))
    return rows


# 표 밖의 항목을 붙일 때 쓰는 이름 — 행의 키는 문서 뿌리부터의 경로('$.version'), 값은 전용 열에 둔다.
# 레코드의 열에 섞지 않아야 열 이름 매칭이 흔들리지 않고, 레코드로 보이지도 않는다.
JSON_EXTRA_COL = "(표 밖의 값)"
_JSON_ROOT = "$"
_HEADER_ROWS = 20       # 상대 파일에서 머리글을 찾아볼 행 수(제목 행이 위에 있을 수 있다)
_HEADER_RECORDS = 200   # 항목의 열 이름을 알아볼 때 살펴볼 레코드 수


class JsonTable(list):
    """JSON 에서 만든 매트릭스 — 값은 보통 리스트와 같고, 어디서 온 표인지를 함께 든다.

      section     표로 쓴 항목 이름. 최상위 배열이면 "", 표가 없어 [경로, 값] 으로 펼쳤으면 None
      sections    표가 될 수 있는 항목 {이름: 레코드 수} — 빈 배열은 0
      columns     레코드의 열 이름
      extra_rows  끝에 붙은 '표 밖의 항목' 행 수(레코드가 아니므로 병합하지 않는다). 그 값은 마지막 열에 있다
      path_col    그 행들의 경로를 둔 열(with_extra_keys)
    """
    section = None
    sections: dict = {}
    columns: list = []
    extra_rows = 0
    path_col = 0


def _is_records(v) -> bool:
    return isinstance(v, list) and bool(v) and all(isinstance(x, dict) for x in v)


def _json_sections(node) -> dict:
    """최상위 객체에서 표가 될 수 있는 항목 {이름: 레코드 수}. 한 단계만 본다."""
    if not isinstance(node, dict):
        return {}
    return {k: len(v) for k, v in node.items() if v == [] or _is_records(v)}


def _json_extra_rows(node: dict, section: str, value=_json_value_to_str) -> list[tuple[str, str]]:
    """표로 쓴 항목을 뺀 나머지 → [(경로, 값)]. 객체 모음은 객체 하나를 한 행(JSON 글자)으로 둔다 —
    필드까지 펼치면 큰 항목이 수십만 행이 된다."""
    rows: list[tuple[str, str]] = []

    def walk(v, path):
        if isinstance(v, (dict, list)) and v:
            items = ([(f"{path}.{k}", x) for k, x in v.items()] if isinstance(v, dict)
                     else [(f"{path}[{i}]", x) for i, x in enumerate(v)])
            if all(isinstance(x, dict) for _p, x in items):
                rows.extend((p, value(x)) for p, x in items)
            else:
                for p, x in items:
                    walk(x, p)
        else:
            rows.append((path, value(v)))

    for k, v in node.items():
        if k != section:
            walk(v, f"{_JSON_ROOT}.{k}")
    # 키가 겹치는 행은 경로가 아니라 내용으로 짝지어진다 — 겹친 경로('Rev' 와 'rev', 'a.b' 와 a 안의 b)는
    # 번호를 붙여 구분한다. 그러지 않으면 서로 다른 항목의 값끼리 비교될 수 있다.
    seen: dict = {}
    for i, (p, v) in enumerate(rows):
        n = seen[p.casefold()] = seen.get(p.casefold(), 0) + 1
        if n > 1:
            rows[i] = (f"{p} ({n})", v)
    return rows


_UTF8_BOM = b"\xef\xbb\xbf"
_UTF16_SNIFF_BYTES = 4096   # BOM 없는 UTF-16 판별에 보는 앞부분 크기


def _sniff_utf16(data: bytes):
    """UTF-16 이면 (코덱, 앞에서 건너뛸 BOM 바이트 수), 아니면 None.

    - BOM FF FE → UTF-16 LE, FE FF → UTF-16 BE. (UTF-8 · cp949 에는 0xFF · 0xFE 바이트가
      없어 BOM 만으로 확정한다.)
    - BOM 이 없으면 NUL 바이트 위치로 본다. 영문 · 숫자 · 구분자가 섞인 표는 UTF-16 LE 면
      홀수 자리, BE 면 짝수 자리가 거의 0 이다. 한쪽 자리에만 NUL 이 몰려 있을 때만 UTF-16
      으로 본다(한글만 있는 BOM 없는 UTF-16 은 판별하지 못한다 — 기존 순서로 간다)."""
    # UTF-32 BOM(FF FE 00 00 · 00 00 FE FF)은 UTF-16 LE BOM 과 앞 두 바이트가 같다 — 먼저 본다.
    if data[:4] == b"\xff\xfe\x00\x00":
        return "utf-32-le", 4
    if data[:4] == b"\x00\x00\xfe\xff":
        return "utf-32-be", 4
    if data[:2] == b"\xff\xfe":
        return "utf-16-le", 2
    if data[:2] == b"\xfe\xff":
        return "utf-16-be", 2
    head = data[:_UTF16_SNIFF_BYTES]
    n = len(head) // 2
    if n < 2 or b"\x00" not in head:
        return None
    z_even = head[0:2 * n:2].count(0)
    z_odd = head[1:2 * n:2].count(0)
    if z_odd >= n * 0.3 and z_even <= n * 0.05:
        return "utf-16-le", 0
    if z_even >= n * 0.3 and z_odd <= n * 0.05:
        return "utf-16-be", 0
    return None


class BrokenUtf16Error(ValueError):
    """UTF-16 으로 확정한 파일인데 바이트가 맞지 않는다(중간에 바이트가 끼었거나 끝이 잘림)."""
    explained = "UTF-16 인코딩이 손상되었습니다.", "원본 파일을 확인하세요."      # file_errors.explained 의 (원인, 할 일)


def _utf16_broken(path: str) -> ValueError:
    kind = "JSON 파일을" if path.lower().endswith(".json") else "CSV 파일을"
    return BrokenUtf16Error(
        f"{kind} 불러오지 못했습니다. UTF-16 인코딩이 손상되었습니다. "
        f"원본 파일을 확인하세요.\n{path}")


# 글자 파일을 읽은 방법 안내 {경로(normcase): (파일 이름 앞 글, 뒤 글)} — 화면이 '비교 완료' 에 덧붙인다(text_decode_note).
_text_notes: dict = {}
# 손상되어 \xNN 꼴로 표시한 자리의 원래 값 {경로(normcase): (값, …)} — 폴더 비교가 원본에 '\xNN' 글자가 적힌
# 파일과 구분한다(text_damage).
_text_damage: dict = {}
_LONE_SURROGATE = re.compile("[\ud800-\udfff]")


def _note_key(path: str) -> str:
    return os.path.normcase(os.path.abspath(path))


def text_decode_note(path: str, name: str = "") -> str:
    """그 파일을 마지막으로 읽을 때 남긴 안내(없으면 ""). 예: 추정한 인코딩, 손상된 바이트 수.
    name 을 주면 파일 이름 대신 쓴다 — 3파일은 사본을 읽어 파일 이름이 사용자가 연 것과 다르다."""
    note = _text_notes.get(_note_key(path)) if path else None
    return (name or os.path.basename(path)).join(note) if note else ""


def text_damage(path: str) -> tuple:
    """그 파일을 마지막으로 읽을 때 손상되어 있던 값들(없으면 빈 튜플)."""
    return _text_damage.get(_note_key(path), ())


def _clear_text_notes(path: str) -> None:
    if path:
        _text_notes.pop(_note_key(path), None)
        _text_damage.pop(_note_key(path), None)


def _show_damage(text: str, path: str, utf8: bool) -> str:
    """풀리지 않은 자리(짝 없는 서로게이트로 들어 있다)를 원래 값이 보이는 글자로 바꾸고 안내를 남긴다.

    utf8 이면 surrogateescape 로 읽은 손상 바이트(\\xNN), 아니면 UTF-16 의 짝 없는 서로게이트(\\uNNNN)다.
    대체 문자로 바꾸면 서로 다른 값이 같아 보이고, 엑셀로 병합하면 그 문자가 저장된다. JSON 은 문자열
    안이라 역슬래시를 겹쳐 써야 같은 글자로 풀린다."""
    found = _LONE_SURROGATE.findall(text)
    if not found:
        return text
    slash = "\\\\" if path.lower().endswith(".json") else "\\"

    def shown(m):
        n = ord(m.group())
        return slash + (f"x{n - 0xDC00:02x}" if utf8 else f"u{n:04x}")

    text = _LONE_SURROGATE.sub(shown, text)
    what = (f"손상된 바이트 {len(found)}개를 \\xNN" if utf8
            else f"손상된 문자 {len(found)}개를 \\uNNNN")
    log.warning("%s 형식으로 표시함 (%s)", what, path)
    if path:
        _text_notes[_note_key(path)] = "⚠ ", f": {what} 형식으로 표시함"
        _text_damage[_note_key(path)] = tuple(found)
    return text


# UTF-8 여러 바이트 글자 한 개 · 그 글자가 중간에 잘린 조각(0x80 이상 한 바이트 포함) 한 개
_UTF8_MULTI = re.compile(rb"[\xc2-\xdf][\x80-\xbf]|[\xe0-\xef][\x80-\xbf]{2}|[\xf0-\xf4][\x80-\xbf]{3}")
_UTF8_DAMAGE = re.compile(rb"[\xe0-\xef][\x80-\xbf]|[\xf0-\xf4][\x80-\xbf]{1,2}|[\x80-\xff]")
_UTF8_JUDGE_BYTES = 256 * 1024   # 첫 손상 자리 앞뒤로 이만큼만 본다(대형 파일에서 판별이 느려지지 않게)


def _mostly_utf8(data: bytes, bad_at: int) -> bool:
    """엄격한 utf-8 이 실패한 파일이 '몇 바이트만 손상된 UTF-8' 인가.

    다른 인코딩의 글에서 UTF-8 글자가 우연히 나오는 일은 드물어(한국어 cp949 약 10%), 온전한 글자가
    손상 자리의 4배 이상이면 UTF-8 로 본다. 글자가 적어 2배 이상이기만 하면 cp949 로는 풀리지 않을 때만
    그렇게 본다."""
    part = data[max(0, bad_at - _UTF8_JUDGE_BYTES):bad_at + _UTF8_JUDGE_BYTES]
    rest, good = _UTF8_MULTI.subn(b" ", part)
    bad = len(_UTF8_DAMAGE.findall(rest))
    if not good or good < bad * 2:
        return False
    if good >= bad * 4:
        return True
    try:
        data.decode("cp949")
        return False
    except UnicodeDecodeError:
        return True


def _ansi_code_page():
    """이 PC 의 Windows ANSI 코드 페이지 (코덱, 표시 이름). Windows 가 아니면 None.
    locale.getpreferredencoding 은 파이썬 UTF-8 모드에서 utf-8 을 돌려주므로 쓰지 않는다."""
    if os.name != "nt":
        return None
    import ctypes
    return "mbcs", f"CP{ctypes.windll.kernel32.GetACP()}"


# 256바이트 모두 서로 다른 글자가 되는 서유럽 표 — cp1252 에 없는 다섯 자리는 latin-1 글자로 채운다.
_CP1252_LOSSLESS = "".join(
    bytes([i]).decode("cp1252", "ignore") or chr(i) for i in range(256))


def _decode_guessed(data: bytes, path: str) -> str:
    """유니코드가 아닌 글자 파일 — 인코딩이 적혀 있지 않으므로 추정하고, 무엇으로 읽었는지 안내를 남긴다.

    PC 의 ANSI 코드 페이지(엑셀의 'CSV' 저장이 쓰는 인코딩) → cp949(한국어) → 서유럽 표 순서. 마지막은 어떤
    바이트도 잃지 않으므로, 글자가 다르게 보일 수는 있어도 바뀐 값이 같아 보이지는 않는다."""
    ansi = _ansi_code_page()
    for codec, label in ([ansi] if ansi else []) + [("cp949", "CP949")]:
        try:
            text = data.decode(codec)
            break
        except UnicodeDecodeError:
            pass
    else:
        text, label = codecs.charmap_decode(data, "strict", _CP1252_LOSSLESS)[0], "CP1252"
    if path:
        _text_notes[_note_key(path)] = "", f" 인코딩: {label}(추정)"
    return text


def _decode_text_bytes(data: bytes, path: str = "") -> str:
    """CSV/TSV · JSON 파일 바이트 → 문자열. 인코딩 판별 순서:
    1) BOM — UTF-8(EF BB BF) · UTF-16 LE(FF FE) · UTF-16 BE(FE FF). BOM 이 있으면 그 인코딩으로
       확정하고, 깨진 바이트만 \\xNN 꼴로 보인다(_show_damage).
    2) BOM 없는 UTF-16(NUL 바이트 패턴) — 엄격히 풀리면 채택.
    3) utf-8 → 몇 바이트만 손상된 utf-8(_mostly_utf8) → 추정(_decode_guessed).
    어느 길로도 대체 문자(U+FFFD)로 바꾸지 않는다 — 서로 다른 값이 같아 보이고 병합하면 저장된다.
    UTF-16 을 먼저 보지 않으면 마지막 대체 경로로 떨어져 'N\\x00a\\x00m…' 처럼 NUL 이 낀
    글자로 읽혀, 머리글이 깨지고 행 대부분이 키 공백/중복으로 빠졌다(실제 StringUsages.csv).

    UTF-16 으로 확정했는데 엄격히 풀리지 않으면(BOM 이 있거나, BOM 없이 NUL 패턴이 맞고 끝 바이트 하나만
    남는 홀수 길이) BrokenUtf16Error 를 낸다. 예전엔 대체 문자로 풀어, 중간에 바이트가 낀 작은 파일이 행이
    빠진 채 경고 없이 '비교 완료' 로 나왔다(검수 보완 2회차 F8). 다만 BOM 으로 확정한 UTF-16 의 바이트 수가
    맞으면(짝수) 짝 없는 서로게이트만 \\uNNNN 꼴로 보이고 안내를 남긴다(3회차).
    UTF-32 LE BOM 처럼 보여도 UTF-32 로 풀리지 않으면 첫 글자가 U+0000 인 UTF-16 LE 로 다시 본다."""
    _clear_text_notes(path)
    if data[:3] == _UTF8_BOM:
        return _show_damage(data[3:].decode("utf-8", "surrogateescape"), path, True)
    sniff = _sniff_utf16(data)
    if sniff is not None:
        enc, skip = sniff
        if skip:
            try:
                return data[skip:].decode(enc)
            except UnicodeDecodeError:
                pass
            if enc == "utf-32-le":
                # FF FE 00 00 — UTF-16 LE BOM 뒤 첫 글자가 U+0000 인 파일과 같다. 다만 UTF-16 LE 로 읽은 글이
                # 첫 글자 뒤에도 NUL 을 품으면 깨진 UTF-32 다(끝 2바이트 잘림 · 2바이트 삽입 · 범위 밖 코드포인트) —
                # 그대로 받으면 모든 칸에 NUL 이 낀 표가 조용히 열렸다(검수 보완 4회차). 그때는 거절한다.
                alt = data[2:]
                if (len(alt) % 2 == 0
                        and "\x00" not in alt.decode("utf-16-le", errors="surrogatepass")[1:]):
                    enc, skip = "utf-16-le", 2
                    try:
                        return data[skip:].decode(enc)
                    except UnicodeDecodeError:
                        pass
            body = data[skip:]
            if enc.startswith("utf-16") and len(body) % 2 == 0:
                # 바이트 수가 맞으면 구조는 온전하다 — 문자열을 자르다 반쪽만 남은 이모지(언리얼 FString ·
                # .NET) 한 글자 때문에 파일 전체를 거절하지 않는다(검수 보완 3회차 F8).
                return _show_damage(body.decode(enc, "surrogatepass"), path, False)
            raise _utf16_broken(path) from None
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            if len(data) % 2:
                try:
                    data[:-1].decode(enc)
                except UnicodeDecodeError:
                    pass
                else:
                    raise _utf16_broken(path) from None
            # NUL 패턴만 닮은 다른 파일 → 기존 순서
    try:
        return data.decode("utf-8")
    except UnicodeDecodeError as e:
        if _mostly_utf8(data, e.start):
            return _show_damage(data.decode("utf-8", "surrogateescape"), path, True)
    return _decode_guessed(data, path)


_DIGITS_AS_ZERO = bytes.maketrans(b"123456789", b"0" * 9)


def _json_load(path: str):
    """JSON 파일을 파싱해 파이썬 객체로 반환. orjson(있으면) → 표준 json 폴백.
    orjson 은 64비트를 넘는 정수를 실수로 바꿔 뒷자리가 다른 두 값이 같아지므로, 숫자가 20자리 이상
    이어지는 파일은 표준 json 으로 읽는다.
    orjson은 UTF-8 bytes 만 받고 선행 BOM을 거부하므로 BOM을 벗겨 넘긴다. UTF-16 이거나
    orjson 이 거부하면 _decode_text_bytes(인코딩 판별)로 푼 문자열을 표준 json 에 넘긴다."""
    _clear_text_notes(path)
    with open(path, "rb") as f:
        data = f.read()
    oj = _get_orjson()
    if (oj is not None and data.translate(_DIGITS_AS_ZERO).find(b"0" * 20) < 0
            and _sniff_utf16(data) is None):
        try:
            return oj.loads(data[3:] if data[:3] == _UTF8_BOM else data)
        except Exception:
            pass   # 손상/비호환 → 표준 json으로 재시도
    return json.loads(_decode_text_bytes(data, path))


def with_extra_keys(data, col):
    """표 밖의 항목 행의 경로를 키 열(그 파일의 col 열)에 둔 표. 옮길 것이 없으면 받은 그대로 돌려준다.

    로더는 키를 몰라 첫 열에 둔다. 키를 다른 열로 바꾸거나 레코드의 열 순서가 두 파일에서 다르면 키가 빈
    행이 되어 비교에서 빠지므로, 비교하기 직전에 화면이 키 열로 옮긴다. data 는 공유 캐시라 고치지 않는다."""
    n = getattr(data, "extra_rows", 0)
    if not n or col is None or col == data.path_col or not 0 <= col < len(data[0]) - 1:
        return data
    out = JsonTable(data)
    out.__dict__.update(data.__dict__)
    for i in range(len(out) - n, len(out)):
        row = out[i] = list(out[i])
        row[col], row[data.path_col] = row[data.path_col], ""
    out.path_col = col
    return out


def load_json_as_matrix(path: str, progress=None, section: str | None = None,
                        columns: list | None = None, value=_json_value_to_str,
                        absent="") -> list[list[str]]:
    """JSON 파일을 비교용 2D 매트릭스로 변환(JsonTable).
    - 객체 배열([ {...}, ... ]) 또는 그 배열을 감싼 객체({"K": [ {...}, ... ]}) 이면:
      첫 행=키 union(객체 등장 순서 보존), 이후 각 객체를 한 행으로 — 표 형태 행 단위 비교.
    - 객체에 다른 항목도 있으면({"version": 1, "rows": [...]}) 레코드가 가장 많은 배열을 표로 쓰고
      나머지는 표 아래에 [경로 | JSON_EXTRA_COL] 행으로 붙인다 — 비교에서 빠지는 값이 없게.
    - 그 외(객체/스칼라/스칼라 배열 등)는 점-경로 평탄화로 [경로, 값] 2열 폴백.
    section 을 주면 그 항목을 표로 쓴다(align_json_tables 가 표를 맞출 때). 그 배열이
    비어 있으면 columns 를 머리글로 쓴다.
    value 는 JSON 값 하나를 셀 글자로 바꾸는 함수, absent 는 레코드에 없는 항목 대신 넘기는 값이다(json_kinds).
    progress(done_rows, total_rows) 콜백을 주면 행 변환 중 주기적으로 호출한다(대형 파일 진행 표시).
    """
    node = _json_load(path)

    sections = _json_sections(node)
    if _is_records(node):
        records, section = node, ""
    else:
        if section not in sections:
            section = max(sections, key=sections.get, default=None)
            if section is not None and not sections[section]:
                section = None                  # 빈 배열뿐 — 표가 없다
        records = node[section] if section is not None else None
    if records is not None:
        # 키 union — 첫 등장 순서 보존
        keys: list[str] = []
        seen: set[str] = set()
        for obj in records:
            for k in obj.keys():
                if k not in seen:
                    seen.add(k)
                    keys.append(k)
        if not records:
            keys = list(columns or [])
        extra = _json_extra_rows(node, section, value) if isinstance(node, dict) else []
        pad = [""] if extra else []             # 표 밖의 값 열
        total = len(records)
        width = len(keys) or bool(extra)        # 열 없는 표에도 경로를 둘 첫 열은 있어야 한다
        head = keys or [""] * width
        matrix = JsonTable([head + [JSON_EXTRA_COL] if extra else list(keys)])
        for i, obj in enumerate(records):
            row = [value(obj.get(k, absent)) for k in keys]
            matrix.append(row + pad if pad else row)
            # 2048행마다 진행 보고(콜백 오버헤드 최소화, 실제 스로틀은 워커가 처리).
            if progress is not None and (i & 0x7FF) == 0:
                progress(i, total)
        for path_str, val in extra:             # 키 열(첫 열)에 경로, 전용 열에 값
            matrix.append([path_str] + [""] * (width - 1) + [val])
        if progress is not None:
            progress(total, total)
        matrix.section, matrix.sections, matrix.columns = section, sections, keys
        matrix.extra_rows = len(extra)
        return matrix

    # 폴백: 평탄화 2열
    matrix = JsonTable([["path", "value"]])
    for path_str, val in _flatten_json(node, value=value):
        matrix.append([path_str, val])
    matrix.sections = sections
    return matrix


def json_kinds(path: str, table) -> list:
    """table(화면에 쓴 JsonTable)과 같은 모양의 표 — 값 자리에 종류 이름(constants.KIND_*)이 있다. 레코드에 없는
    항목은 종류를 알 수 없어 "" 이고, 열 이름과 경로는 그대로다."""
    kinds = load_json_as_matrix(path, section=table.section, columns=table.columns, value=_json_kind, absent=_ABSENT)
    return with_extra_keys(kinds, table.path_col)


def align_json_tables(paths, tables) -> list:
    """함께 비교할 파일들의 JSON 이 **같은 항목**을 표로 쓰게 맞춰 다시 읽는다 → 맞춘 표 목록.

    파일 하나만 보고 고르면 레코드 수가 바뀌었을 때 A 는 items, B 는 monsters 를 표로 써서 모든 칸이
    변경으로 떴다. 모든 JSON 에 있는 항목 중 레코드가 있는 파일이 많은 것 → 상대 파일(엑셀 등)의 머리글과
    열 이름이 많이 겹치는 것 → 레코드 합이 큰 것 순으로 쓴다. 맞출 항목이 없으면 받은 그대로 돌려준다."""
    out = list(tables)
    mine = [i for i, d in enumerate(out) if getattr(d, "sections", None)]
    others = [d for i, d in enumerate(out) if d and i not in mine]
    if not mine or len(mine) + len(others) < 2:
        return out
    counts = [out[i].sections for i in mine]
    names = [n for n in counts[0] if all(n in c for c in counts) and any(c[n] for c in counts)]
    if not names:
        return out
    overlap = dict.fromkeys(names, 0)
    if others and len(names) > 1:
        heads = [{str(v).strip() for v in row} for d in others for row in d[:_HEADER_ROWS]]
        node = _json_load(paths[mine[0]])
        for n in names:
            cols = {k for rec in node[n][:_HEADER_RECORDS] for k in rec}
            overlap[n] = max(len(cols & h) for h in heads)
    name = max(names, key=lambda n: (sum(1 for c in counts if c[n]), overlap[n],
                                     sum(c[n] for c in counts)))
    for i in mine:
        if out[i].section != name:
            out[i] = load_json_as_matrix(paths[i], section=name)
    columns = next((out[i].columns for i in mine if out[i].sections.get(name)), [])
    for i in mine:
        if not out[i].sections.get(name):       # 빈 배열 — 다른 파일의 머리글을 빌린다
            out[i] = load_json_as_matrix(paths[i], section=name, columns=columns)
    return out


def json_section_note(*tables, names=("A", "B")) -> str:
    """JSON 들의 표가 다른 이름의 항목에서 왔을 때의 안내(같거나 표가 아니면 ""). 칸에는 드러나지 않는다."""
    found = [(name, d.section) for name, d in zip(names, tables) if getattr(d, "section", None) is not None]
    if len({section for _n, section in found}) < 2:
        return ""
    return "표 항목 이름이 다름: " + ", ".join(f"{name} {section or '(없음)'}" for name, section in found)


class CsvTable(list):
    """CSV/TSV 에서 만든 매트릭스 — 값은 보통 리스트와 같고, 어떤 구분자로 읽었는지를 함께 든다.

      delim    읽은 구분자
      default  확장자의 구분자(.tsv 는 탭, 그 외는 쉼표)
      guessed  내용을 보고 고른 구분자인가(확장자나 'sep=' 줄로 정했으면 거짓)
      options  이 파일만으로는 확실하지 않은 다른 구분자 {구분자: 그 구분자로 읽은 앞부분}
      joined   구분자를 바꿔 읽어 나뉜 값 — 쉼표로 읽었으면 한 셀이었을 '1;Apfel' 같은 글자들
    """
    delim = default = ","
    guessed = False
    options: dict = {}
    joined: frozenset = frozenset()


_DELIM_NAMES = {",": "쉼표", ";": "세미콜론", "\t": "탭", "|": "세로줄"}
_SEP_LINE = re.compile(r'"?sep=([^\w\s"]|\t)"?(?:\r\n|\r|\n|\Z)', re.IGNORECASE)
_CSV_SNIFF_CHARS = 64 * 1024     # 구분자를 고를 때 보는 앞부분


def _csv_head(text: str, delim: str) -> list:
    """앞부분을 그 구분자로 읽은 행들(빈 줄 제외). 읽히지 않으면 []."""
    try:
        rows = list(csv.reader(io.StringIO(text[:_CSV_SNIFF_CHARS], newline=""), delimiter=delim))
    except csv.Error:
        return []
    if len(text) > _CSV_SNIFF_CHARS:
        rows = rows[:-1]                 # 중간에 끊긴 행
    return [r for r in rows if r]


def _is_table(rows: list) -> bool:
    """두 행 이상이 모두 같은 열 수이고, 값이 있는 열이 둘 이상인가."""
    return (len(rows) > 1 and len({len(r) for r in rows}) == 1
            and sum(any(col) for col in zip(*rows)) > 1)


def _guess_delimiter(text: str) -> tuple:
    """(구분자, options, joined) — 쉼표로는 표가 되지 않고 다른 하나로만 표가 될 때만 바꾼다. 애매하면 쉼표다."""
    head = text[:_CSV_SNIFF_CHARS]
    found = {d: _csv_head(text, d) for d in ("\t", ";") if d in head}
    if not found:
        return ",", {}, frozenset()
    comma = _csv_head(text, ",")
    if _is_table(comma):
        return ",", {d: rows for d, rows in found.items() if _is_table(rows)}, frozenset()
    # 쉼표로 나눈 칸이 더 많은 행이 있으면(설명 글의 쉼표일 수도, 들쭉날쭉한 쉼표 파일일 수도 있다)
    # 첫 행에 쉼표가 없고 세 행 이상일 때만 바꾼다
    widest = max((len(r) for r in comma), default=0)
    plain_head = bool(comma) and len(comma[0]) == 1
    good = [d for d, rows in found.items() if _is_table(rows)
            and (len(rows[0]) >= widest or plain_head and len(rows) > 2)]
    if len(good) == 1:
        return good[0], {}, frozenset(v for r in comma for v in r if good[0] in v)
    return ",", {d: rows for d, rows in found.items() if rows}, frozenset()


def load_csv_as_matrix(path: str, progress=None, delimiter: str | None = None) -> list[list[str]]:
    """CSV/TSV → 문자열 매트릭스(비교/미리보기용, CsvTable).
    - 구분자: 첫 줄의 'sep=;' 표시(표에는 넣지 않는다) → delimiter 인수(align_tables 가 짝에 맞출 때) →
      .tsv 는 탭 → 내용(_guess_delimiter).
    - 인코딩: _decode_text_bytes — BOM(UTF-8 · UTF-16 LE/BE) → BOM 없는 UTF-16 → utf-8 →
      추정(PC 의 ANSI 코드 페이지 · cp949 · 서유럽).
    - ragged(열 수 불균일) 행은 최대 열 수로 빈칸 패딩 — 그리드/비교가 직사각형을 가정."""
    default = "\t" if os.path.splitext(path)[1].lower() == ".tsv" else ","
    with open(path, "rb") as f:
        text = _decode_text_bytes(f.read(), path)
    options, joined, sep = {}, frozenset(), _SEP_LINE.match(text)
    if sep:
        delim, text = sep.group(1), text[sep.end():]
    elif delimiter or default == "\t":
        delim = delimiter or default
    else:
        delim, options, joined = _guess_delimiter(text)
    guessed = not sep and delim != default
    # newline="" — 파일을 newline="" 로 연 것과 같다(따옴표 안 줄바꿈을 csv 가 그대로 받는다).
    try:
        try:
            rows = list(csv.reader(io.StringIO(text, newline=""), delimiter=delim))
        except csv.Error:
            if not guessed:
                raise
            delim, guessed, joined = default, False, frozenset()   # 고른 구분자로는 끝까지 읽히지 않는다
            rows = list(csv.reader(io.StringIO(text, newline=""), delimiter=delim))
    except csv.Error as e:
        # 예: BOM 은 UTF-16 인데 중간에 바이트가 하나 끼어 정렬이 깨진 파일 — 줄바꿈·쉼표가 엉뚱한 글자로
        # 풀려 나머지 전부가 한 칸이 된다. 예전엔 'field larger than field limit (131072)' 만 떴다.
        raise explained(ValueError(
            f"CSV 파일을 불러오지 못했습니다. 셀이 너무 길거나 따옴표가 닫히지 않았습니다. "
            f"파일 형식과 인코딩을 확인하세요.\n{path}\n({e})"),
            "셀이 너무 길거나 따옴표가 닫히지 않았습니다.", "파일 형식과 인코딩을 확인하세요.") from e
    width = max((len(r) for r in rows), default=0)
    matrix = CsvTable(r + [""] * (width - len(r)) for r in rows)
    matrix.delim, matrix.default, matrix.guessed = delim, default, guessed
    matrix.options, matrix.joined = options, joined
    if progress is not None:
        progress(len(matrix), len(matrix))
    return matrix


def _same_layout(rows: list, other: list) -> bool:
    """앞부분을 이렇게 나눈 것이 이미 읽은 다른 파일의 표와 맞나 — 첫 행에 같은 셀이 있거나 똑같은 행이 있다."""
    if not other:
        return False
    if len(rows[0]) > 1 and {v for v in rows[0] if v.strip()} & set(other[0]):
        return True
    mine = {tuple(r) for r in rows if len(r) > 1 and any(r)}
    return any(tuple(r) in mine for r in other[:2 * len(rows)])


def align_tables(paths, tables) -> list:
    """함께 비교할 파일들을 같은 방법으로 읽게 맞춘다 — CSV 의 구분자, JSON 의 표 항목.

    구분자가 확실하지 않은 CSV 는, 그 구분자로 읽은 다른 파일의 표와 맞으면 같은 구분자로 다시 읽는다.
    거꾸로 다른 파일(엑셀 등)이 나누지 않은 값('a;b')을 한 셀에 그대로 두고 있으면, 내용을 보고 고른
    구분자를 거두고 쉼표로 읽는다 — 'a;b' 꼴의 값이 든 1열 목록이다."""
    out = list(tables)
    for i, d in enumerate(tables):
        for delim, rows in getattr(d, "options", {}).items():
            if any(getattr(o, "delim", None) == delim and _same_layout(rows, o) for o in tables):
                out[i] = load_csv_as_matrix(paths[i], delimiter=delim)
                break
    for delim in {d.delim for d in tables if getattr(d, "joined", None)}:
        joined = frozenset().union(*(d.joined for d in tables if getattr(d, "delim", None) == delim))
        if any(getattr(o, "delim", None) != delim and not joined.isdisjoint(chain.from_iterable(o))
               for o in out):
            for i, d in enumerate(out):
                if getattr(d, "delim", None) == delim and d.guessed:
                    out[i] = load_csv_as_matrix(paths[i], delimiter=d.default)
    return align_json_tables(paths, out)


def delimiter_note(*tables, names=("A", "B")) -> str:
    """CSV 를 확장자와 다른 구분자로 읽었을 때의 안내(없으면 "")."""
    found = [(n, d) for n, d in zip(names, tables) if isinstance(d, CsvTable) and d]
    if all(d.delim == d.default for _n, d in found):
        return ""

    def text(d, guessed):
        return _DELIM_NAMES.get(d.delim, f"'{d.delim}'") + ("(추정)" if guessed else "")
    if len({d.delim for _n, d in found}) == 1:
        return "구분자: " + text(found[0][1], any(d.guessed for _n, d in found))
    return "구분자가 다름: " + ", ".join(f"{n} {text(d, d.guessed)}" for n, d in found)


def _load_values_uncached(path: str, progress=None, sheet_name=None) -> list[list]:
    """확장자별 로드 — 캐시 없이 원래 파이썬 경로(1fabaa7 의 load_values_any 본문 그대로)."""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".json":
        return load_json_as_matrix(path, progress)
    if ext == ".uasset":
        return load_uasset_as_matrix(path)
    if ext in _CSV_EXTS:
        return load_csv_as_matrix(path, progress)
    return _decode_results(_load_values_pass(path, progress, sheet_name), path, sheet_name)


def _store_values(key, data, provenance, only_if_absent=False) -> None:
    """캐시에 (data, provenance) 를 넣고 크기를 줄인다. 호출자가 잠금을 잡고 부른다."""
    if only_if_absent and key in _values_cache:
        return
    _values_cache[key] = (data, provenance)
    _values_cache.move_to_end(key)
    while len(_values_cache) > _VALUES_CACHE_MAX:
        _values_cache.popitem(last=False)


def _load_values_python_only(key, path: str, progress=None, sheet_name=None) -> list[list]:
    """python_only_reads() 안의 load_values_any(읽기 설계 v2 6.3)."""
    with _values_cache_lock:
        entry = _values_cache.get(key)
        if entry is not None and entry[1] == PROV_PY:
            _values_cache.move_to_end(key)
            return entry[0]
        # 저장 검증은 비교에 시작만 알리고 기존처럼 다른 로더와 독립해서 읽는다.
        _load_started(key)
        _verifier_reads[key] = _verifier_reads.get(key, 0) + 1
    try:
        data = _load_values_uncached(path, progress, sheet_name)
        with _values_cache_lock:
            _store_values(key, data, PROV_PY, only_if_absent=True)
        return data
    finally:
        with _values_cache_lock:
            _verifier_reads[key] -= 1
            if not _verifier_reads[key]:
                del _verifier_reads[key]



_NATIVE_LOAD_EXTS = (".xlsx", ".xlsm")


def _native_load(mod, path, sheet_name):
    if sheet_name is not None and not isinstance(sheet_name, str):
        from . import native
        raise native.NativeRefused("R.arg")
    r = mod.load_values(path, sheet_name, ErrorText)
    if not isinstance(r, list):
        from . import native
        raise native.NativeRefused("R.result")
    return r


def _load_values_front(path: str, progress=None, sheet_name=None, native_scope=None):
    """xlsx/xlsm 값 읽기의 네이티브 앞단(읽기 설계 v2 7.3). (data, 출처) 를 돌려준다.

    네이티브가 답하면 원래 calamine 성공 경로처럼 progress 를 한 번 부르고, 그 콜백이
    예외를 내면 원래 함수처럼 openpyxl 로 다시 읽는다(콜백 경계 유지). 네이티브를 안
    쓰거나 거절·실패하면 원래 함수(_load_values_pass)가 그대로 읽는다."""
    if getattr(_read_ctx, "python_misses", False):
        return _load_values_uncached(path, progress, sheet_name), PROV_PY
    from . import native
    ext = os.path.splitext(path)[1].lower()
    if ext not in _EXCEL_EXTS:
        return _load_values_uncached(path, progress, sheet_name), PROV_PY
    scope = native_scope if native_scope is not None else native.Scope.standalone("read:load")
    reason = scope.read_bypass_reason("load_values")
    if reason is None and ext not in _NATIVE_LOAD_EXTS:
        reason = "ext"
    if reason is not None:
        scope.bypass("load_values", reason)
        return _load_values_uncached(path, progress, sheet_name), PROV_PY
    vals = scope.dispatch("load_values", _native_load, path, sheet_name, requires="load_values")
    if vals is native.FALLBACK:
        return _load_values_uncached(path, progress, sheet_name), PROV_PY
    vals = _decode_results(vals, path, sheet_name)
    try:
        if progress is not None:
            progress(len(vals), len(vals))
        return vals, PROV_NATIVE
    except Exception:
        log.debug("calamine 로드 실패, openpyxl 폴백: %s", path, exc_info=True)
        return _decode_results(_load_values_pass_openpyxl(path, progress, sheet_name), path, sheet_name), PROV_PY


def load_values_any(path: str, progress=None, sheet_name=None, *, native_scope=None) -> list[list]:
    """확장자별 '값' 매트릭스만 반환 — 비교/미리보기의 단일 경로.
    xlsx는 calamine 캐시값(폴백 openpyxl), json/uasset은 해당 매트릭스.
    (path, mtime, sheet) 캐시로 중복 로드를 피한다. 서로 다른 파일/시트는 여전히 병렬로
    로드되고(각자 다른 키), 같은 (path, sheet)를 동시에 요청한 경우엔 한 번만 로드하고
    나머지는 그 결과를 기다린다(in-flight 디둡). 로드 자체는 락 밖에서 수행한다.
    python_only_reads() 안에서는 파이썬 경로와 "py" 캐시 항목만 쓴다(읽기 설계 v2 6.3)."""
    key = _values_cache_key(path, sheet_name)
    if in_python_only_reads():
        return _load_values_python_only(key, path, progress, sheet_name)
    while True:
        with _values_cache_lock:
            cached = _values_cache.get(key)
            if cached is not None:
                _values_cache.move_to_end(key)
                return cached[0]
            ev = _values_loading.get(key)
            if ev is None:
                ev = threading.Event()
                _values_loading[key] = ev
                _load_started(key)
                break                       # 이 스레드가 로드 담당
        ev.wait(30)                         # 다른 스레드가 로딩 중 → 기다렸다 캐시 재확인

    # 로드 담당 — 실패해도 대기자가 무한 대기하지 않도록 이벤트/플래그를 반드시 정리.
    try:
        data, provenance = _load_values_front(path, progress, sheet_name, native_scope)
    except BaseException:
        with _values_cache_lock:
            _values_loading.pop(key, None)
        ev.set()
        raise

    with _values_cache_lock:
        _store_values(key, data, provenance)
        _values_loading.pop(key, None)
    ev.set()
    return data


# 수식 셀 판별용 — 시트 XML에서 <c r="C2" ...><f ...> 형태(셀 여는 태그 직후 <f>)를 찾는다.
# 공유/배열 수식의 후속 셀도 빈 <f .../>를 가지므로 모두 수식으로 잡힌다.
_FORMULA_CELL_RE = re.compile(rb'<c\b[^>]*\br="([A-Z]+)(\d+)"[^>]*>\s*<f[\s>/]')


def _col_letters_to_idx(letters: bytes) -> int:
    """열 문자(bytes, 예: b'C')를 0-based 열 인덱스로. (openpyxl.utils 의존 없이)"""
    idx = 0
    for b in letters:
        idx = idx * 26 + (b - 64)   # 'A'=65 → 1
    return idx - 1


def _sheet_xml_path_in_zip(z: zipfile.ZipFile, sheet_name) -> str:
    """sheet_name에 해당하는 워크시트 XML의 zip 내부 경로. 미지정/실패 시 첫 시트.

    해석 자체는 ooxml 모듈(단일 출처)에 위임하고, **관대한 폴백 정책만 여기 남긴다** —
    읽기/미리보기는 실패보다 첫 시트라도 보여주는 게 낫다. 쓰기 경로는 반대로 raise 한다
    (엉뚱한 시트를 덮어쓰면 데이터가 손상되므로). 자세한 배경은 ooxml 모듈 docstring 참고.
    """
    return (ooxml.sheet_path_by_name(z, sheet_name)
            or ooxml.first_sheet_path(z)
            or ooxml.DEFAULT_SHEET_PATH)


def load_formula_flags_any(path: str, sheet_name=None) -> set:
    """'수식으로 계산된 셀' 좌표 집합 {(row0, col0), ...} (0-based, 값 매트릭스와 동일 좌표계).
    - xlsx 계열: 시트 XML을 직접 정규식 스캔해 <f> 요소를 가진 셀을 찾는다.
      openpyxl 객체 모델을 만들지 않아 대형 시트에서도 수십 ms(구 openpyxl 경로는 초 단위).
    - json/uasset: 수식 개념이 없어 빈 집합.
    실패 시 빈 집합 — 수식 표시(파랑 폰트) 없이 동작한다."""
    ext = os.path.splitext(path)[1].lower()
    if ext in (".json", ".uasset") or ext in _CSV_EXTS:
        return set()
    try:
        with zipfile.ZipFile(path) as z:
            sheet_path = _sheet_xml_path_in_zip(z, sheet_name)
            try:
                data = z.read(sheet_path)
            except KeyError:
                return set()
    except Exception:
        return set()
    head = cell_scan._SHEET_DATA.search(data)
    if head is not None and head.group(1):          # 이름공간 접두(x:)를 쓰는 파일
        data = data.replace(b"</" + head.group(1), b"</").replace(b"<" + head.group(1), b"<")
    # 행 경계로 끊어 읽고 <f 가 없는 토막은 건너뛴다. 시트 전체를 한 번에 훑으면 수식이 없는 큰 시트에서 정규식이
    # 0.2초 넘게 실행권을 쥐어 화면이 멈춘다(3파일은 자동 병합을 준비하자마자 뒤 스레드에서 읽는다).
    flags = set()
    pos, size = 0, len(data)
    while pos < size:
        end = data.find(b"</row>", pos + (1 << 19))
        end = size if end < 0 else end
        if data.find(b"<f", pos, end) >= 0:
            for m in _FORMULA_CELL_RE.finditer(data, pos, end):
                row0 = int(m.group(2)) - 1
                col0 = _col_letters_to_idx(m.group(1))
                if row0 >= 0 and col0 >= 0:
                    flags.add((row0, col0))
        pos = end
    return flags


# 결과가 저장되지 않은 수식과 배열 수식의 범위 — 비교를 읽을 때(백그라운드) 채우고 화면 · 저장 확인이 다시 쓴다.
_UNCACHED_MAX = 32
_uncached_cache: "OrderedDict[tuple, tuple]" = OrderedDict()
# 배열 수식의 범위는 저장한 뒤(clear_values_cache)나 여러 시트를 연 뒤에도 준비 안내가 쓴다 — 거의 빈 목록이라 따로
# 오래 둔다. 열쇠에 수정 시각이 있어 바뀐 파일은 다시 읽는다.
_ARRAY_MAX = 1024
_array_cache: "OrderedDict[tuple, list]" = OrderedDict()


def uncached_formulas(path: str, sheet_name=None, *, scan: bool = True) -> dict:
    """계산 결과가 저장되지 않은 수식 칸 {(행0, 열0): 수식} (cell_scan.uncached_formulas). 없거나 못 읽으면 {}.
    값으로는 빈 셀로 보인다. scan=False 면 이미 읽어 둔 것만 본다(화면 스레드용)."""
    return _scanned_formulas(path, sheet_name, scan)[0]


def array_ranges(path: str, sheet_name=None, *, scan: bool = True) -> list:
    """여러 칸을 채우는 배열 수식의 범위(cell_scan.array_ranges). 없거나 못 읽으면 []. scan 은 위와 같다."""
    key = _values_cache_key(path, sheet_name) if path else None
    with _values_cache_lock:
        found = _array_cache.get(key)
    return _scanned_formulas(path, sheet_name, scan)[1] if found is None else found


def _scanned_formulas(path: str, sheet_name, scan: bool) -> tuple:
    """(결과가 저장되지 않은 수식, 배열 수식의 범위) — 시트 XML 은 한 번만 푼다."""
    if not path or os.path.splitext(path)[1].lower() not in _EXCEL_EXTS:
        return {}, []
    key = _values_cache_key(path, sheet_name)
    with _values_cache_lock:
        if key in _uncached_cache:
            _uncached_cache.move_to_end(key)
            return _uncached_cache[key]
    if not scan:
        return {}, []
    uncached, arrays, read = {}, [], False
    try:
        data = _sheet_xml(path, sheet_name) or b""
        arrays, read = cell_scan.array_ranges(data), bool(data)
        uncached = cell_scan.uncached_formulas(data)
    except Exception:
        log.warning("결과가 없는 수식을 찾지 못했습니다: %s", path, exc_info=True)
    found = (uncached, arrays)
    with _values_cache_lock:
        if read:
            _array_cache[key] = arrays
        while len(_array_cache) > _ARRAY_MAX:
            _array_cache.popitem(last=False)
        _uncached_cache[key] = found
        while len(_uncached_cache) > _UNCACHED_MAX:
            _uncached_cache.popitem(last=False)
    return found


def same_uncached_formulas(path_a: str, path_b: str, sheet_name=None) -> bool:
    """**값이 모두 같은** 두 시트에서 결과가 저장되지 않은 수식의 본문도 같은가.

    결과가 없는 수식은 값으로는 빈 셀이라, 본문이 다르거나 한쪽에만 수식이 있어도 같은 파일로 보였다. 결과가
    저장된 수식은 본문을 견주지 않는다(값으로 비교한다)."""
    if not path_a or not path_b:
        return True
    try:
        # 시트 XML 이 바이트까지 같으면(zip 의 크기 · CRC) 압축을 풀지 않는다. .xls 등은 둘 다 None 이다.
        a, b = (_sheet_info(p, sheet_name) for p in (path_a, path_b))
        if (a and (a.file_size, a.CRC)) == (b and (b.file_size, b.CRC)):
            return True
        # 시트가 수백 개인 파일도 도므로 캐시(uncached_formulas)를 거치지 않고 시트마다 파일을 한 번만 연다
        xml = [_zip_member(p, info) if info else b"<x/>" for p, info in ((path_a, a), (path_b, b))]
        a, b = (cell_scan.uncached_formulas(x) for x in xml)
        if a == b:
            return True
        where = {pos for pos in a.keys() | b.keys() if a.get(pos) != b.get(pos)}
        fa, fb = (cell_scan.formulas_at(x, where) for x in xml)
        return all(fa.get(pos) == fb.get(pos) for pos in where)
    except Exception:                       # 읽을 수 없는 모양 — 값 비교의 답을 따른다
        log.debug("결과가 없는 수식을 비교하지 못했습니다: %s · %s", path_a, path_b, exc_info=True)
        return True


def list_sheet_names(path: str) -> list[str]:
    """비교용 시트 탭 표시에 쓸 시트 이름 목록.
    - xlsx 계열/미지 확장자: read_only 워크북의 sheetnames (행 순회 없이 workbook.xml만
      파싱되므로 대용량 파일에도 저렴함).
    - json/uasset: 시트 개념이 없어 빈 목록 반환.
    실패 시 빈 목록 — 시트 탭 없이 기존 단일 시트 동작으로 폴백된다.
    """
    ext = os.path.splitext(path)[1].lower()
    if ext in (".json", ".uasset") or ext in _CSV_EXTS:
        return []
    # (path, mtime) 캐시 — 파일 로드/새로고침/탭 재구성 시 반복 open 제거.
    # mtime이 바뀌면 키가 달라져 자동 무효화된다.
    try:
        mtime = os.path.getmtime(path)
    except OSError:
        mtime = None
    key = (path, mtime)
    cached = _sheet_names_cache.get(key)
    if cached is not None:
        return list(cached)   # 호출부 변형 방지용 방어 복사
    # 빠른 경로: xl/workbook.xml만 읽어 시트명 추출(~5ms). openpyxl은 대형 xlsm에서
    # 공유문자열까지 로드해 수 초 걸리므로(로드 시 A/B 양쪽 호출→블로킹) 회피한다.
    names = _sheet_names_from_zip(path)
    if names is None:
        # 폴백: openpyxl (비표준 zip 구조 등)
        try:
            wb = _open_workbook(path, data_only=True)
            try:
                names = list(wb.sheetnames)
            finally:
                _safe_close(wb)
        except Exception:
            log.debug("시트명 목록 로드 실패(빈 목록 폴백): %s", path, exc_info=True)
            return []
    _sheet_names_cache[key] = names
    return list(names)


_WORKBOOK_SHEET_RE = re.compile(r'<sheet\b[^>]*\bname="([^"]*)"')


def _sheet_names_from_zip(path: str):
    """xl/workbook.xml에서 시트 이름을 문서 순서대로 추출(고속). 실패 시 None."""
    try:
        with zipfile.ZipFile(path) as z:
            data = z.read("xl/workbook.xml").decode("utf-8", errors="replace")
    except Exception:
        return None
    return [html.unescape(n) for n in _WORKBOOK_SHEET_RE.findall(data)]

_warm_started = False
_warm_lock = threading.Lock()
# 선로드가 **끝났는지** 알리는 신호. sys.modules 로는 알 수 없다 — 파이썬은 import 가
# 시작되는 순간 모듈 객체를 거기 넣어 두기 때문에, 아직 실행 중인 모듈도 '있다'고 나온다.
warm_done = threading.Event()


def warm_fallback_readers() -> None:
    """폴백용 무거운 모듈을 **백그라운드에서** 미리 올려 둔다. 창이 뜬 뒤 한 번 부른다.

    openpyxl 은 평소엔 안 쓴다 — 값 읽기는 calamine(Rust)이 하고, 좌표 변환은
    colref 가 한다. 그래서 모듈 수준 import 를 걷어내 시작을 1초 넘게 줄였다.

    그런데 **안 쓰는 게 아니라 가끔 쓴다.** .xls/.xlsb/암호 걸린 .xlsx 를 열면 시트
    이름을 얻으려고 openpyxl 로 폴백하는데(list_sheet_names), 그 호출은 GUI 스레드에서
    난다. 거기서 처음 import 하면 창이 **0.9초 멈춘다**(실측 0.868s, 2회차는 0.003s).
    저장 쪽도 같다 — 행 삭제가 섞인 공유 수식 저장은 openpyxl.formula.translate 를 쓴다.

    시작 경로에서는 빼고, 창이 뜬 **뒤에** 따로 올린다. 사용자가 파일을 고르는 동안
    끝나므로 멈춤이 사라진다. 실패해도 조용히 넘어간다 — 그때 가서 제자리에서
    import 하면 되고, 지금 막아야 할 일이 아니다.
    """
    global _warm_started
    with _warm_lock:
        if _warm_started:
            return
        _warm_started = True

    def _run():
        try:
            # formula.translate 를 올리면 openpyxl 패키지 전체가 함께 올라온다 —
            # 읽기 폴백(load_workbook)과 저장 폴백(Translator)을 한 번에 덮는다.
            import openpyxl.formula.translate  # noqa: F401
        except Exception:
            log.debug("openpyxl 선로드 실패 — 필요할 때 다시 시도한다", exc_info=True)
        finally:
            warm_done.set()

    threading.Thread(target=_run, name="warm-openpyxl", daemon=True).start()

