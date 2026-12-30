# -*- coding: utf-8 -*-
"""값 외 차이 — 화면의 값은 같은데 수식 · 값 종류 · 행과 시트의 순서 · 매크로가 다른 곳을 찾는다(Qt 없음).

알리기만 한다. 비교 결과 · 병합 · 저장은 바꾸지 않고, 확인할 수 없으면 다르다고 하지 않는다.

찾기(백그라운드에서 부른다)
· compare_cells      : 비교 화면의 매트릭스에서 수식 · 값 종류가 다른 셀 {(화면 행, 화면 열): Note}.
· sheet_differences  : 값이 자리까지 모두 같은 시트에서 다른 점의 이름 집합. check_sheets 는 여러 시트를 본다(시트 탭).
· file_differences   : 값이 같은 두 파일에서 다른 점의 이름(폴더 비교). 매크로도 본다.
· moved_rows · sheet_order_differs : 순서만 바뀐 행 수 · 시트 순서. 읽는 파일이 없거나 작아 어디서든 부를 수 있다.
· check              : 비교 화면이 쓰는 묶음 — 셀 · 행 순서 · 시트 순서 · 매크로를 한 번에 확인한다.
  매크로는 vba.macros_differ 가 본다.

보이기
· count · note_stops : 셀 개수와 이동할 자리.
· summary_text · stop_text · cell_tip : 상태바 항목 · 이동 문구 · 셀 툴팁.
"""
import bisect
import functools
import os
import re
import time
import zipfile
from collections import Counter, namedtuple

from . import cell_scan, loaders, native, native_read, ooxml, vba
from .colref import column_index_from_string
from .constants import (BOOL_FALSE, BOOL_TRUE, KIND_ARRAY, KIND_BOOL, KIND_DATE, KIND_ERROR, KIND_NULL, KIND_NUMBER,
                        KIND_OBJECT, KIND_TEXT, STATUS_SAME)
from .logutil import log

FORMULA, KIND, MACRO = "수식", "값 종류", "매크로"
_KINDS = frozenset((KIND_TEXT, KIND_NUMBER, KIND_BOOL, KIND_NULL, KIND_OBJECT, KIND_ARRAY))     # JSON 에서 나오는 것

# 이보다 크면 확인하지 않는다: 시트 XML 의 푼 크기, 시트 하나의 수식 수, JSON 파일의 크기. 이 상한에서 늘어나는 최대
# 메모리는 시트가 약 0.5GB, JSON 이 약 0.8GB 로, 같은 파일을 읽어 비교하는 데 쓰는 것보다 적다.
MAX_SHEET = 200 << 20
MAX_FORMULAS = 500_000
MAX_JSON = 50 << 20

# kind = FORMULA | KIND, values = 파일마다 — 수식이면 본문, 공유 수식의 뒤 셀이면 cell_scan.formula_text 의 두 인수,
# 수식이 없으면 None. 값 종류면 종류 이름. 알 수 없는 파일은 "".
Note = namedtuple("Note", "kind values")


class TooLarge(Exception):
    """확인하지 않는 크기 — str() 이 상태바에 적을 문구다."""


class Stopped(Exception):
    """stop() 이 참이라 그만두었다."""


def taking_turns(stop):
    """물을 때마다 그동안 일한 만큼 쉬는 stop(). 쉬지 않고 돌면 화면을 그리는 데 1초쯤 걸린다(5만 행 실측): 셀을 그릴
    때마다 화면 스레드가 파이썬 실행권을 새로 받는데, 매번 이쪽이 내놓기를 기다린다."""
    since = time.monotonic()

    def ask() -> bool:
        nonlocal since
        time.sleep(min(time.monotonic() - since, 0.1))
        since = time.monotonic()
        return stop()
    return ask


# ── 셀 ──────────────────────────────────────────────────────────────────────

def compare_cells(paths, sheet, tables, matrix, row_meta, col_meta, ref=0, stop=lambda: False) -> dict:
    """비교한 시트에서 값은 같은데 수식이나 값 종류가 다른 셀 {(화면 행, 화면 열): Note}.

    paths · tables   파일 경로와 비교에 쓴 표(JSON 의 종류를 같은 모양으로 읽는다). 2파일은 (A, B), 3파일은
                     (왼쪽, 가운데, 오른쪽)
    matrix · row_meta · col_meta   비교 결과 그대로. col_meta 는 None 이어도 된다
    ref              기준 파일의 자리 — 2파일은 0, 3파일은 1(가운데). 나머지를 하나씩 기준과 비교해 합친다
    stop()           참이면 Stopped 를 던지고 그만둔다. 512KB 또는 수천 셀마다 부른다

    상태가 STATUS_SAME 인 셀만 본다. 수식 셀은 수식만 본다 — 결과의 종류는 다시 계산하면 정해진다. Excel(.xlsx · .xlsm)끼리와 JSON 끼리만 보고 나머지는
    빈 결과다. 큰 파일은 TooLarge, 읽지 못하면 그 예외를 그대로 던진다. 파일이 비교한 뒤에 바뀌었는지는 부르는 쪽이
    확인한다(바뀌었으면 자리가 어긋난다)."""
    n = len(paths)
    rows = row_meta or [(r,) * n for r in range(len(matrix))]
    cols = col_meta or [(c,) * n for c in range(max(map(len, matrix), default=0))]

    def step():
        if stop():
            raise Stopped

    def same_value(r, c):
        return r < len(matrix) and c < len(matrix[r]) and matrix[r][c][0] == STATUS_SAME

    if _is_json(paths[ref]):
        return _json_cells(paths, tables, rows, cols, ref, same_value, step)
    infos = [p and loaders._sheet_info(p, sheet) for p in paths]
    links = _links([p for p, info in zip(paths, infos) if info])
    sides = [i for i in range(n) if i != ref and infos[i] and infos[ref]
             and not (_same_xml(infos[i], infos[ref]) and links.get(paths[i]) == links.get(paths[ref]))]
    if not sides:
        return {}
    _check_size(any(info and info.file_size > MAX_SHEET for info in infos))
    sheets = [_read_sheet(paths[i], sheet, step, links) if i in sides or i == ref else ({}, {}) for i in range(n)]
    for i in range(n):
        if infos[i] and i not in sides:
            sheets[i] = sheets[ref]                     # 시트 XML 이 기준과 같다

    formulas, kinds = set(), set()
    for i in sides:
        same = SameFormula(_line_map(rows, i, ref), _line_map(cols, i, ref),
                           _unchanged_sheets(paths[i], paths[ref]), _own_prefix(paths[ref], sheet))
        found = _formula_cells(sheets[i][0], sheets[ref][0], rows, cols, i, ref, same, same_value, step)
        formulas.update(found)
        kinds.update(p for p in _text_cells(sheets[i][1], sheets[ref][1], rows, cols, i, ref)
                     if same_value(*p) and matrix[p[0]][p[1]][1] != ""
                     and (rows[p[0]][i], cols[p[1]][i]) not in sheets[i][0])

    def formula(i, r, c):
        if not infos[i]:
            return ""
        at = (rows[r][i], cols[c][i])
        f = sheets[i][0].get(at)
        return f and (f[0] if f[1:] == (0, 0) else (at, f))

    def kind(i, r, c):
        at_r, at_c = rows[r][i], cols[c][i]
        if not infos[i] or at_r is None or at_c is None:
            return ""
        return KIND_TEXT if sheets[i][1].get(at_r, 0) >> at_c & 1 else _untyped_kind(matrix[r][c][i + 1])

    out = {p: _kind_note(*(kind(i, *p) for i in range(n))) for p in kinds - formulas}
    out.update((p, Note(FORMULA, tuple(formula(i, *p) for i in range(n)))) for p in formulas)
    _release(sheets)
    return out


def _is_json(path) -> bool:
    return bool(path) and os.path.splitext(path)[1].lower() == ".json"


def _same_xml(a, b) -> bool:
    return (a.file_size, a.CRC) == (b.file_size, b.CRC)


def _check_size(too_large) -> None:
    if too_large:
        raise TooLarge("시트가 커서 수식과 값 종류는 확인하지 않음")


# 수식 속 외부 통합 문서의 번호 — 뒤에 시트나 이름이 온다. 표 참조의 열 이름 [1] 과 구분한다.
# 글자 상수는 건너뛰고, 따옴표로 감싼 시트 이름은 괄호나 쉼표가 있어도 끝까지 본다('[1]Plan (2)'!B3)
_LINK = re.compile(r'''"(?:[^"]|"")*"|'\[(\d+)\]((?:[^']|'')*'!)|'(?:[^']|'')*'|(?<![\w\]\[])\[(\d+)\](?=[^\[\],()]*!)''')


@functools.lru_cache(maxsize=64)
def _linked_books(path, _stat):
    try:
        with zipfile.ZipFile(path) as z:
            return ooxml.linked_books(z)
    except Exception:  # noqa: BLE001 - 알 수 없으면 번호만 본다
        return None


def _links(paths) -> dict:
    """파일 → 외부 통합 문서의 이름들. 하나라도 읽지 못하면 {} — 번호로는 같은 문서인지 알 수 없다."""
    out = {p: _linked_books(p, (os.stat(p).st_mtime_ns, os.path.getsize(p))) for p in paths}
    return {} if None in out.values() else out


def _name_links(formulas, books) -> None:
    """[1] 을 [파일 이름.xlsx] 로 바꾼다 — 번호는 파일마다 달라 [1] 끼리도 다른 문서일 수 있다."""
    def name(m):
        quoted, rest, bare = m.groups()
        n = int(quoted or bare or 0)
        book = books[n - 1] if 0 < n <= len(books) else ""
        if not book:
            return m.group()
        book = "[%s]" % book.replace("'", "''")
        return "'" + book + rest if quoted else book
    known = {}
    for at, (body, r, c) in formulas.items():
        if "[" in body:
            if body not in known:
                known[body] = _LINK.sub(name, body)
            formulas[at] = known[body], r, c


def _read_sheet(path, sheet, step, links) -> tuple:
    data = loaders._sheet_xml(path, sheet)
    if data is None:
        raise ValueError("시트 XML 을 읽지 못했습니다: %s" % path)

    def check(n):
        step()
        _check_size(n > MAX_FORMULAS)
    formulas, texts = cell_scan.formulas_and_texts(data, check)
    check(len(formulas))
    if links.get(path):
        _name_links(formulas, links[path])
    return formulas, texts


def _release(sheets) -> None:
    """수식 수십만 개를 한꺼번에 버리면 그동안 화면 스레드가 멈춘다 — 하나씩 버린다."""
    for formulas, _texts in sheets:
        while formulas:
            formulas.popitem()


def _untyped_kind(value: str) -> str:
    """글자 칸이 아닌 셀의 종류 — 화면의 글자로 안다."""
    if value in (BOOL_TRUE, BOOL_FALSE):
        return KIND_BOOL
    if value[:1] == "#":
        return KIND_ERROR
    try:
        float(value)
        return KIND_NUMBER
    except ValueError:
        return KIND_DATE


def _formula_cells(fa, fb, rows, cols, i, j, same, same_value, step):
    """수식이 다른 셀의 화면 자리 — fa · fb 는 파일 i · j 의 수식."""
    row_at = {m[i]: r for r, m in enumerate(rows) if m[i] is not None and m[j] is not None}
    col_at = {m[i]: c for c, m in enumerate(cols) if m[i] is not None and m[j] is not None}
    for n, (pa, a) in enumerate(fa.items()):
        if not n & 4095:
            step()
        r, c = row_at.get(pa[0]), col_at.get(pa[1])
        if r is None or c is None or not same_value(r, c):
            continue
        pb = rows[r][j], cols[c][j]
        b = fb.get(pb)
        if b is None or not same(a, b, pa, pb):
            yield r, c
    row_at = {m[j]: r for r, m in enumerate(rows) if m[i] is not None and m[j] is not None}
    col_at = {m[j]: c for c, m in enumerate(cols) if m[i] is not None and m[j] is not None}
    for pb in fb:
        r, c = row_at.get(pb[0]), col_at.get(pb[1])
        if r is not None and c is not None and (rows[r][i], cols[c][i]) not in fa and same_value(r, c):
            yield r, c


def _text_cells(ta, tb, rows, cols, i, j):
    """한쪽만 글자 칸인 셀의 화면 자리 — ta · tb 는 {행: 열들의 비트}."""
    paired = [(c, m[i], m[j]) for c, m in enumerate(cols) if m[i] is not None and m[j] is not None]
    if all(c == a == b for c, a, b in paired):          # 열이 그대로면 비트째로 비교한다
        keep = sum(1 << c for c, _a, _b in paired)

        def differ(a, b):
            return (a ^ b) & keep
    else:
        @functools.lru_cache(maxsize=4096)
        def differ(a, b):
            return sum(1 << c for c, ca, cb in paired if (a >> ca ^ b >> cb) & 1)
    for r, m in enumerate(rows):
        if m[i] is not None and m[j] is not None:
            bits = differ(ta.get(m[i], 0), tb.get(m[j], 0))
            while bits:
                yield r, (bits & -bits).bit_length() - 1
                bits &= bits - 1


def _json_cells(paths, tables, rows, cols, ref, same_value, step) -> dict:
    n = len(paths)
    sides = [i for i in range(n) if i != ref and _is_json(paths[i])]
    if not sides:
        return {}
    if any(_is_json(p) and os.path.getsize(p) > MAX_JSON for p in paths):
        raise TooLarge("파일이 커서 값 종류는 확인하지 않음")
    kinds = []
    for p, table in zip(paths, tables):
        step()
        kinds.append(loaders.json_kinds(p, table) if _is_json(p) else [])

    def kind(line, c):
        k = line[c] if c is not None and c < len(line) else ""
        return k if k in _KINDS else ""                 # 열 이름 · 경로는 종류가 아니다

    out = {}
    straight = all(set(m) == {c} for c, m in enumerate(cols))
    for r, m in enumerate(rows):
        if not r & 4095:
            step()
        lines = [kinds[i][m[i]] if m[i] is not None and m[i] < len(kinds[i]) else () for i in range(n)]
        if straight and all(lines[i] == lines[ref] for i in sides):
            continue
        for c, at in enumerate(cols):
            base = kind(lines[ref], at[ref])
            if base and any(kind(lines[i], at[i]) not in ("", base) for i in sides) and same_value(r, c):
                out[r, c] = _kind_note(*(kind(lines[i], at[i]) for i in range(n)))
    return out


@functools.lru_cache(maxsize=256)
def _kind_note(*values) -> Note:
    return Note(KIND, values)                           # 조합이 몇 가지뿐이라 셀마다 만들지 않는다


# ── 값이 같은 시트 · 파일 ──────────────────────────────────────────────────────

def sheet_differences(path_a: str, path_b: str, sheet=None, unchanged=lambda _prefix: True,
                      stop=lambda: False) -> set:
    """값이 자리까지 모두 같은 시트에서 다른 점 — {FORMULA, KIND} 의 부분집합.

    unchanged 는 '다른 시트도 값이 같은가' 다. 'DATA!' 처럼 대문자로 바꾸고 따옴표를 뺀 접두를 받는다(sheet_prefix).
    모든 시트의 값이 같으면 기본값을 그대로 쓴다. 예외는 compare_cells 와 같다."""
    def step():
        if stop():
            raise Stopped
    infos = [loaders._sheet_info(p, sheet) for p in (path_a, path_b)]
    if None in infos:
        return set()
    links = _links((path_a, path_b))
    if _same_xml(*infos) and links.get(path_a) == links.get(path_b):
        return set()
    _check_size(any(info.file_size > MAX_SHEET for info in infos))
    sheets = (fa, ta), (fb, tb) = [_read_sheet(p, sheet, step, links) for p in (path_a, path_b)]
    same = SameFormula(_same_line, _same_line, unchanged, "")
    out = set()
    if fa.keys() != fb.keys() or any(not same(f, fb[at], at, at) for at, f in fa.items()):
        out.add(FORMULA)
    step()
    if ta != tb:
        values = loaders.load_values_any(path_a, None, sheet)
        for r in ta.keys() | tb.keys():
            bits, row = ta.get(r, 0) ^ tb.get(r, 0), values[r] if r < len(values) else ()
            if bits and any(v != "" and bits >> c & 1 and (r, c) not in fa for c, v in enumerate(row)):
                out.add(KIND)                           # 빈 글자 칸과 빈 셀은 같게 보고, 수식 셀은 보지 않는다
                break
    _release(sheets)
    return out


def check_sheets(paths, names, changed, ref, stop) -> dict:
    """값이 같은 시트들의 다른 점 {시트: (FORMULA, KIND) 의 일부}. names 는 확인할 시트, changed 는 값이 다른 시트,
    paths · ref 는 compare_cells 와 같다. 큰 시트는 건너뛴다."""
    moved = {sheet_prefix(s) for s in changed}
    out = {}
    for name in names:
        found = set()
        for p in paths[:ref] + paths[ref + 1:]:
            try:
                found |= sheet_differences(paths[ref], p, name, lambda prefix: prefix not in moved, stop)
            except TooLarge:
                continue
        if found:
            out[name] = tuple(k for k in (FORMULA, KIND) if k in found)
    return out


def file_differences(path_a: str, path_b: str, stop=lambda: False) -> tuple:
    """값이 같은 두 파일(folder_compare.content_equal 이 참)에서 다른 점의 이름 — (FORMULA, KIND, MACRO) 의 일부.
    큰 시트는 건너뛴다. 읽지 못하면 예외를, stop() 이 참이면 Stopped 를 던진다."""
    if stop():
        raise Stopped
    if _is_json(path_a):
        if max(map(os.path.getsize, (path_a, path_b))) > MAX_JSON:
            return ()
        paths = (path_a, path_b)
        tables = loaders.align_json_tables(paths, [loaders.load_values_any(p) for p in paths])
        a, b = (loaders.json_kinds(p, t) for p, t in zip(paths, tables))
        return (KIND,) if any(x != y and x in _KINDS and y in _KINDS
                              for ra, rb in zip(a, b) if ra != rb for x, y in zip(ra, rb)) else ()
    if not all(native_read.native_ext(p) for p in (path_a, path_b)):
        return ()
    found = set()
    for sheet in loaders.list_sheet_names(path_a) or [None]:
        try:
            found |= sheet_differences(path_a, path_b, sheet, stop=stop)
        except TooLarge:
            continue
        if len(found) == 2:
            break
    if vba.macros_differ(path_a, path_b):
        found.add(MACRO)
    return tuple(name for name in (FORMULA, KIND, MACRO) if name in found)


# ── 순서 ─────────────────────────────────────────────────────────────────────

def moved_rows(row_meta, key_row: int, ref: int, side: int) -> int:
    """side 파일이 ref 파일과 **순서만 다르게** 둔 행 수. 모든 파일에 있는 키 행 아래의 행을 ref 의 순서로 늘어놓고,
    side 행 번호의 가장 긴 증가 부분열 밖에 있는 행을 센다. 내용으로 짝지은 행(같은 키 묶음)도 넣는다 — 빼면 묶음 안의
    정렬과 묶음끼리 자리를 바꾼 것이 잡히지 않는다. 행 순서로 비교했으면(키 없음) 늘 0 이다."""
    order = sorted((m for r, m in enumerate(row_meta) if r > key_row and None not in m), key=lambda m: m[ref])
    tails = []
    for m in order:
        k = bisect.bisect_left(tails, m[side])
        tails[k:k + 1] = [m[side]]
    return len(order) - len(tails)


def sheet_order_differs(path_a: str, path_b: str) -> bool:
    """두 파일에 모두 있는 시트들의 순서가 다른가."""
    a, b = (loaders.list_sheet_names(p) for p in (path_a, path_b))
    return [s for s in a if s in set(b)] != [s for s in b if s in set(a)]


# ── 비교 화면 ─────────────────────────────────────────────────────────────────

# cells = compare_cells 의 결과, skipped = 셀을 확인하지 않은 까닭("" 이면 확인함). moved · sheet_order · macros
# 는 기준과 비교한 파일마다 하나씩이다.
Found = namedtuple("Found", "cells skipped moved sheet_order macros")


def check(paths, sheet, tables, matrix, row_meta, col_meta, key_row, ref, stop) -> Found:
    """비교 화면의 시트 하나와 그 파일들의 값 외 차이. 인수와 예외는 compare_cells 와 같다(큰 파일은 skipped 로 준다)."""
    try:
        cells, skipped = compare_cells(paths, sheet, tables, matrix, row_meta, col_meta, ref, stop), ""
    except TooLarge as e:
        cells, skipped = {}, str(e)
    sides = [i for i in range(len(paths)) if i != ref]
    return Found(cells, skipped, [moved_rows(row_meta, key_row, ref, i) for i in sides],
                 [sheet_order_differs(paths[ref], paths[i]) for i in sides],
                 [vba.macros_differ(paths[ref], paths[i]) for i in sides])


# ── 문구 ─────────────────────────────────────────────────────────────────────

def count(notes: dict) -> tuple:
    """(수식이 다른 셀 수, 값 종류가 다른 셀 수)."""
    n = Counter(note.kind for note in notes.values())
    return n[FORMULA], n[KIND]


def plain_formula(note: Note, i: int) -> bool:
    """i 번째 파일의 그 셀에 있는 것이 병합할 수 있는 수식인가 — 배열 수식 · 데이터 표는 옮길 수 없다."""
    f = note.values[i] if note.kind == FORMULA else None
    text = f[1][0] if isinstance(f, tuple) else f
    return bool(text) and not text.startswith(cell_scan.ARRAY)


def note_stops(notes: dict) -> list:
    """이동할 셀 [(화면 행, 화면 열)], 위에서부터. 같은 열에서 이어진 같은 종류의 셀은 한 묶음이라 첫 셀만 넣는다."""
    return sorted((r, c) for (r, c), note in notes.items()
                  if (r - 1, c) not in notes or notes[r - 1, c].kind != note.kind)


def summary_text(formulas: int, kinds: int, moved=(0,), sheet_order=(False,), macros=(False,), names=None) -> str:
    """상태바 항목 '값 외 차이: 수식 4개 · 값 종류 2개 · 행 순서 3개 · 시트 순서 · 매크로'. 다른 점이 없으면 "".

    moved · sheet_order · macros 는 기준과 비교한 파일마다 하나씩이다. 3파일은 names=("왼쪽", "오른쪽")을 주면
    '행 순서(왼쪽 3개, 오른쪽 1개) · 매크로(왼쪽)' 처럼 어느 쪽인지 적는다."""
    def sides(title, values, unit=""):
        if names is None:
            return title + (f" {values[0]:,}{unit}" if unit else "") if values[0] else ""
        found = [name + (f" {v:,}{unit}" if unit else "") for name, v in zip(names, values) if v]
        return "%s(%s)" % (title, ", ".join(found)) if found else ""
    parts = [formulas and f"{FORMULA} {formulas:,}개", kinds and f"{KIND} {kinds:,}개",
             sides("행 순서", moved, "개"), sides("시트 순서", sheet_order), sides(MACRO, macros)]
    parts = [p for p in parts if p]
    return "값 외 차이: " + " · ".join(parts) if parts else ""


_MAX_TEXT = 200


def _shown(note: Note, names) -> list:
    """['A: =B2*2', 'B: 수식 없음'] — 모르는 파일은 뺀다."""
    out = []
    for name, value in zip(names, note.values):
        if value == "":
            continue
        if note.kind == KIND:
            text = value
        elif value is None:
            text = "수식 없음"
        else:
            text = "=" + _NEW_FUNCTION.sub("", value if isinstance(value, str) else cell_scan.formula_text(*value))
            if text[1:2] == cell_scan.ARRAY:
                text = "{=%s}" % text[2:]               # Excel 의 수식 입력줄과 같은 모양
        out.append("%s: %s" % (name, text if len(text) <= _MAX_TEXT else text[:_MAX_TEXT] + "…"))
    return out


def stop_text(note: Note, i: int, n: int, names=("A", "B"), title="값 외 차이") -> str:
    """이동했을 때의 상태바 문구. i 는 1부터."""
    return "  | ".join(["%s %d/%d: %s" % (title, i, n, note.kind)] + [" ".join(s.split()) for s in _shown(note, names)])


def cell_tip(note: Note, names=("A", "B"), mergeable: bool = False) -> str:
    """셀 툴팁 — 서식 없는 글자다. 첫 줄이 보통 글자라 Qt 는 수식의 '<' 를 태그로 읽지 않는다.
    mergeable 은 '수식 포함' 이 켜져 있어 이 셀의 수식을 병합할 수 있는가."""
    title = "수식이 다릅니다." if note.kind == FORMULA else "값 종류가 다릅니다."
    return "\n".join([title + (" 수식을 병합할 수 있습니다." if mergeable else " 값이 같아 병합 대상이 아닙니다.")] + _shown(note, names))


# ── 수식 비교 ─────────────────────────────────────────────────────────────────

# 문자열 상수 | 시트 접두 + (셀 | 열 범위 | 행 범위) | 낱말(함수 · 이름) | 숫자 | [
_TOKEN = re.compile(r'''("(?:[^"]|"")*")'''
                    rf'''|((?:\[[^\]]*\])?(?:'(?:[^']|'')*'|{ooxml.NAME_FIRST}{ooxml.NAME_REST}*)!)?'''
                    r'''(?:(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![\w.(\[!])'''
                    r'''|(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![\w.(\[!])'''
                    r'''|(\$?)(\d+):(\$?)(\d+)(?![\w.(\[!]))'''
                    rf'''|({ooxml.NAME_FIRST}{ooxml.NAME_REST}*)|(\d[\d.]*(?:[Ee][+-]?\d+)?)|(\[)''')
_NEW_FUNCTION = re.compile(r"(?:_xlfn\.|_xlws\.)+", re.I)
_NO_ARGUMENT = re.compile(r"\(\s*\)")
_AFTER_COMMA = re.compile(r",\s+")
_REF = "\x01"                           # 글자 조각에서 참조가 있던 자리


def sheet_prefix(name: str) -> str:
    """시트 이름을 수식의 접두와 비교할 모양으로 — 'Data' → 'DATA!'."""
    return name.upper().replace("'", "") + "!"


def _parse(formula, pos) -> tuple:
    """수식 → (글자 조각들, 참조들). 참조 = (시트 접두, 0 행 | 1 열, 절대인가, 0부터 센 번호).

    적는 방법만 다른 것은 같은 조각이 되게 한다: 문자열 밖의 대소문자, 시트 이름의 따옴표, 이름을 모르는 외부 통합 문서의 번호,
    새 함수 앞의 _xlfn. · _xlws., TRUE() 와 TRUE, 쉼표 뒤의 공백(다른 공백은 교차 연산자일 수 있어 둔다)."""
    text, moved = formula[0].replace("\r\n", "\n"), formula[1:]
    shape, refs, last, i, sheet = [], [], 0, 0, ""

    def plain(to):
        shape.append(_AFTER_COMMA.sub(",", text[last:to]).replace("'", "").upper())
    while (m := _TOKEN.search(text, i)) is not None:
        plain(m.start())
        string, prefix, ca, cl, ra, rw, c1a, c1, c2a, c2, r1a, r1, r2a, r2, word, number, _bracket = m.groups()
        i = last = m.end()
        if string or number:
            shape.append(m.group().upper() if number else string)
        elif word:
            word = _NEW_FUNCTION.sub("", word.upper())
            shape.append(word)
            empty = _NO_ARGUMENT.match(text, i) if word in ("TRUE", "FALSE") else None
            if empty is not None:
                i = last = empty.end()
        elif m.group() == "[":                          # 표 참조 — 짝이 맞는 ] 까지 글자다. ' 뒤의 괄호는 열 이름이다
            depth = 1
            while i < len(text) and depth:
                i += text[i] == "'"
                depth += {"[": 1, "]": -1}.get(text[i:i + 1], 0)
                i += 1
            shape.append(text[last - 1:i])
            last = i
        else:
            prefix = re.sub(r"^\[\d+\]", "[]", (prefix or "").upper().replace("'", ""))
            if prefix or text[m.start() - 1:m.start()] != ":":
                sheet = prefix                          # Data!B2:C9 의 C9 는 Data 시트다
            shape.append(prefix + _REF)
            for axis, dollar, n in ((0, ra, rw), (1, ca, cl), (1, c1a, c1), (1, c2a, c2), (0, r1a, r1), (0, r2a, r2)):
                if n:
                    n = (column_index_from_string(n) if axis else int(n)) - 1
                    refs.append((sheet, axis, bool(dollar), n if dollar else n + moved[axis]))
    plain(len(text))
    return shape, refs


_RELATIVE_ROW = re.compile(r'''("(?:[^"]|"")*"|'(?:[^']|'')*'|\[[^\]]*\])|(?<![\w$.])(\$?[A-Za-z]{1,3})(\d+)(?![\w.(\[!])''')
_ROW_RANGE = re.compile(r"\d:\$?\d")                   # 5:5 — _by_distance 가 거리로 적지 못하는 행 번호


def _by_distance(formula, row) -> tuple:
    """상대 참조의 행을 그 셀에서 떨어진 거리로 적은 수식 — 같은 식을 아래로 채운 셀은 모두 같은 값이 된다."""
    parts = _RELATIVE_ROW.split(formula[0])
    parts[3::4] = [n and int(n) + formula[1] - row for n in parts[3::4]]
    return (formula[2], *parts)


class SameFormula:
    """두 셀의 수식이 같은 식인가 — 행 · 열이 밀려 번호만 바뀐 참조는 같게 본다.

    same_row · same_col (A 번호, B 번호) = 이 시트에서 짝지은 줄인가(_line_map).
    unchanged(시트 접두) = 그 시트가 두 파일에서 같은가. 같은 시트를 가리키면 번호까지 같아야 한다 — 이 시트의 행이 밀려도
    그쪽 번호는 바뀌지 않는다. 바뀐 시트와 외부 통합문서를 가리키는 번호는 그쪽의 행이 밀려 바뀌었을 수 있어 세지 않는다.
    own = 이 시트를 이름으로 적은 접두."""

    def __init__(self, same_row, same_col, unchanged, own):
        self._same_line, self._unchanged, self._own = (same_row, same_col), unchanged, own
        self._known = {}

    def __call__(self, a, b, at_a, at_b) -> bool:
        """a · b = (본문, 행 차이, 열 차이), at_a · at_b = 그 셀의 (행, 열)."""
        if a[0] == b[0] and a[1:] == b[1:] and (at_a == at_b or a[1:] == (0, 0)):
            return True
        if not a[0] or not b[0]:                        # 데이터 표 등 본문이 없는 수식은 비교할 수 없다
            return True
        # 한 열을 채운 수식은 답이 모두 같다 — 거리로 적은 것끼리 한 번만 본다
        da, db = _by_distance(a, at_a[0]), _by_distance(b, at_b[0])
        ranges = _ROW_RANGE.search(a[0]) or _ROW_RANGE.search(b[0])
        if da == db and (at_a[1] == at_b[1] or not a[2]) and not ranges and (at_a[0] == at_b[0] or "!" not in a[0]):
            return True
        key = (da, db, at_a[0] - at_b[0], at_a[1], at_b[1])
        if ranges:
            return self._judge(a, b, at_a, at_b)[0]
        same = self._known.get(key)
        if same is None:
            same, everywhere = self._judge(a, b, at_a, at_b)
            if everywhere:
                self._known[key] = same
        return same

    def _judge(self, a, b, at_a, at_b) -> tuple:
        """(같은가, 거리로 적은 모양과 행이 밀린 만큼이 같은 다른 행에서도 그런가)."""
        (shape_a, refs_a), (shape_b, refs_b) = _parse(a, at_a), _parse(b, at_b)
        if shape_a != shape_b or [r[1:3] for r in refs_a] != [r[1:3] for r in refs_b]:
            return False, True
        everywhere = True
        for (sheet, axis, fixed, na), (_sheet, _axis, _fixed, nb) in zip(refs_a, refs_b):
            if sheet not in ("", self._own):
                if na != nb and sheet[0] != "[" and self._unchanged(sheet):
                    return False, True
                continue
            if not fixed and na - at_a[axis] == nb - at_b[axis]:
                continue
            everywhere = everywhere and (fixed or axis == 1)    # 상대 참조의 행 번호는 셀마다 달라 답도 다를 수 있다
            if na != nb and not self._same_line[axis](na, nb):
                return False, everywhere
        return True, everywhere


def _same_line(a, b) -> bool:
    return a == b


def _line_map(metas, i, j):
    """(파일 i 의 줄 번호, 파일 j 의 줄 번호) → 같은 자리인가. 짝지은 줄이거나, 가까운 짝에서 떨어진 거리가 같으면
    그렇다. 한쪽에만 있는 줄은 거리에서 뺀다 — 줄을 더하면 늘어나는 범위의 끝(B2:B10 → B2:B11)이 같게 된다."""
    pairs = sorted((m[i], m[j]) for m in metas if m[i] is not None and m[j] is not None)
    to = dict(pairs)

    def side(k, other):
        paired = sorted(p[k == j] for p in pairs)
        only = sorted(m[k] for m in metas if m[k] is not None and m[other] is None)

        def near(n, up):
            """(가까운 짝, 거리) — up 이면 아래쪽 줄, 아니면 위쪽 줄에서 찾는다."""
            x = bisect.bisect_left(paired, n) if up else bisect.bisect_right(paired, n) - 1
            if not 0 <= x < len(paired):
                return None, None if up else n - bisect.bisect_right(only, n)
            lo, hi = sorted((paired[x], n))
            return paired[x], hi - lo - bisect.bisect_right(only, hi) + bisect.bisect_left(only, lo)
        return near
    near_a, near_b = side(i, j), side(j, i)

    def same(a, b):
        if to.get(a, -1) == b:
            return True
        for up in (False, True):
            (pa, gap_a), (pb, gap_b) = near_a(a, up), near_b(b, up)
            if gap_a is not None and gap_a == gap_b and to.get(pa) == pb:
                return True
        return False
    return same


def _own_prefix(path, sheet) -> str:
    name = sheet if sheet is not None else next(iter(loaders.list_sheet_names(path)), None)
    return sheet_prefix(name) if name else ""


def _unchanged_sheets(path_a, path_b):
    """시트 접두 → 그 시트의 값이 두 파일에서 같은가. 시트마다 한 번만 확인한다. 없는 시트는 False."""
    names, known = None, {}

    def unchanged(prefix) -> bool:
        nonlocal names
        if names is None:
            names = [{sheet_prefix(s): s for s in loaders.list_sheet_names(p)} for p in (path_a, path_b)]
        name = names[0].get(prefix)
        if name is None or names[1].get(prefix) != name:
            return False
        if prefix not in known:
            infos = [loaders._sheet_info(p, name) for p in (path_a, path_b)]
            known[prefix] = None not in infos and _same_xml(*infos) or _same_values(path_a, path_b, name)
        return known[prefix]
    return unchanged


def _same_values(path_a, path_b, sheet) -> bool:
    scope = native.Scope("read:value-notes")
    try:
        return not native_read.changed_sheets(
            [path_a, path_b], [sheet], scope, 0,
            lambda s: loaders.load_values_any(path_a, None, s) != loaders.load_values_any(path_b, None, s))
    finally:
        log.info(scope.finish())
