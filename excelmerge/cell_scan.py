"""시트 XML 에서 값 읽기 도구가 알려 주지 않는 칸만 찾는다(Qt · 파일 접근 없음).

· error_cells       : 오류 칸(t="e")의 글자 — calamine 은 빈 글자로 준다.
· escaped_results   : 글자 결과(t="str") 가운데 _x000D_ 처럼 적힌 것의 실제 글자 — 두 도구 모두 적힌 그대로 준다.
· uncached_formulas : 계산 결과가 저장되지 않은 수식(<f> 만 있고 <v> 가 비어 있음) — 보고서 생성 도구가 쓴 파일에
                      흔하다. 값 읽기로는 빈 셀과 구분되지 않는다. 결과가 빈 글자인 수식(t="str")은 넣지 않는다.
· formulas_and_texts: 모든 수식과 글자 칸의 자리 — 값은 같은데 수식이나 종류가 다른 셀을 찾을 때 쓴다.
· hidden_rows       : 숨기거나 필터에 걸러진 행 — SUBTOTAL 은 그 행을 빼고 계산한다.
· array_ranges      : 여러 칸을 채우는 배열 수식의 범위. 첫 칸에만 <f> 가 있어 나머지는 일반 값처럼 보인다.

큰 시트에서도 싸야 한다(비교마다 돈다). 칸을 모두 풀지 않고 해당 칸의 자리만 찾아 앞뒤를 읽는다. 셀에 좌표(r)가
없는 등 그 방법으로 확신할 수 없는 시트만 XML 로 다시 읽는다. 좌표는 모두 0부터 센다.
"""
import functools
import html
import io
import re

_TAG_C = re.compile(rb"<(?:[A-Za-z_][\w.-]*:)?c((?:\s[^<>]*?)?)(/?)>")
_TAG_F = re.compile(rb"<(?:[A-Za-z_][\w.-]*:)?f((?:\s[^<>]*?)?)(/?)>")
_REF = re.compile(rb"""\sr\s*=\s*["']([A-Za-z]{1,3})(\d+)["']""")
_IS_STR = re.compile(rb"""\st\s*=\s*["']str["']""")
_SHARED = re.compile(rb"""\st\s*=\s*["']shared["']""")
_SI = re.compile(rb"""\ssi\s*=\s*["'](\d+)["']""")
_ARRAY = re.compile(rb"""\st\s*=\s*["'](?:array|dataTable)["']""")
_INPUT = re.compile(rb"""\s(r1|r2|dt2D|dtr)\s*=\s*["'](\w+)["']""")
_SPAN = re.compile(rb"""\sref\s*=\s*["']([A-Za-z]{1,3})(\d+):([A-Za-z]{1,3})(\d+)["']""")
_V = re.compile(rb"<(?:[A-Za-z_][\w.-]*:)?v(?:\s[^<>]*)?>([^<]*)<")
_ESCAPED = re.compile(r"_x00([0-9A-Fa-f]{2})_")
_HIDDEN_ROW = re.compile(rb"""<(?:[A-Za-z_][\w.-]*:)?row(?=\s)(?=[^<>]*?\shidden\s*=\s*["'](?:1|true)["'])[^<>]*?\sr\s*=\s*["'](\d+)["']""")
_SHEET_DATA = re.compile(rb"<((?:[A-Za-z_][\w.-]*:)?)sheetData[\s>/]")


ARRAY = "\x02"                    # formulas_and_texts 의 본문 앞에 붙는 표지 — 여러 값을 함께 계산하는 배열 수식 · 데이터 표


class _Irregular(Exception):
    """훑기로 확신할 수 없는 모양 — XML 로 읽는다."""


def _text(raw: bytes) -> str:
    """수식 본문의 글자. 줄 끝은 XML 의 규칙대로 \n 하나로 읽는다 — \r 이 남으면 저장할 때 &#13; 이 되어 Excel 이 열지 못한다."""
    return html.unescape(raw.decode("utf-8", errors="replace").replace("\r\n", "\n").replace("\r", "\n"))


def _col(letters) -> int:
    n = 0
    for b in letters.upper():
        n = n * 26 + b - 64
    return n - 1


def _pos(attrs: bytes) -> tuple:
    m = _REF.search(attrs)
    if m is None:
        raise _Irregular
    return int(m.group(2)) - 1, _col(m.group(1))


def error_cells(data: bytes) -> list:
    """오류 칸 [(행, 열, 오류 글자)] — 글자가 비어 있는 칸은 뺀다."""
    if b'"e"' not in data and b"'e'" not in data:
        return []
    try:
        return _scan_errors(data)
    except _Irregular:
        return [(r, c, v) for r, c, el in _cells(data) if el.get("t") == "e" and (v := _child(el, "v"))]


def _scan_errors(data) -> list:
    out = []
    for quoted in (b'"e"', b"'e'"):
        at = data.find(quoted)
        while at >= 0:
            start = data.rfind(b"<", 0, at)
            tag = _TAG_C.match(data, start) if start >= 0 else None
            if tag is not None and tag.end() > at and data[start:at].rstrip(b" \t\r\n=").endswith(b"t") \
                    and not tag.group(2):
                end = data.find(b"</" + data[start + 1:tag.start(1)], tag.end())
                if end < 0:
                    raise _Irregular
                v = _V.search(data, tag.end(), end)
                if v is not None and v.group(1):
                    out.append((*_pos(tag.group(1)), _text(v.group(1))))
                elif b"<!" in data[tag.end():end]:
                    raise _Irregular
            at = data.find(quoted, at + 3)
    return out


def has_escape(text: str) -> bool:
    return "_x00" in text and _ESCAPED.search(text) is not None


def unescape(text: str) -> str:
    """_x000D_ 꼴로 적힌 글자를 실제 글자로 — 보통 글자 칸을 읽는 도구(calamine)와 같은 범위 _x00HH_ 만 푼다. Excel 은
    제어 문자와 '_' 만 이렇게 적는다. 더 풀면 다른 도구가 적은 'item_x1234_y' 가 칸 종류에 따라 다르게 읽힌다."""
    return _ESCAPED.sub(lambda m: chr(int(m.group(1), 16)), text)


def escaped_results(data: bytes) -> list:
    """글자 결과(t="str")에 _x00HH_ 가 든 칸 [(행, 열, 실제 글자)]. Excel 은 수식 결과의 CR 등을 이렇게 적는다."""
    try:
        return _scan_escaped(data)
    except _Irregular:
        return [(r, c, unescape(v)) for r, c, el in _cells(data)
                if el.get("t") == "str" and has_escape(v := _child(el, "v"))]


def _scan_escaped(data) -> list:
    out = []
    at = data.find(b"_x00")
    while at >= 0:
        start, end = data.rfind(b"<", 0, at), data.find(b"<", at)
        v = _V.match(data, start) if start >= 0 else None
        if v is None:
            if data.startswith(b"<!", start):
                raise _Irregular                    # CDATA · 주석
        else:
            prefix = data[start + 1:data.index(b"v", start)]
            c_at = data.rfind(b"<" + prefix + b"c", 0, start)      # 없는 글자를 찾으면 매번 시트 처음까지 훑는다
            tag = _TAG_C.match(data, c_at) if c_at >= 0 else None
            if tag is None:
                raise _Irregular
            text = _text(v.group(1).replace(b"\r\n", b"\n").replace(b"\r", b"\n"))
            if _IS_STR.search(tag.group(1)) and has_escape(text):
                out.append((*_pos(tag.group(1)), unescape(text)))
        at = data.find(b"_x00", end) if end >= 0 else -1
    return out


@functools.lru_cache(maxsize=8)
def _blank_formula_res(p: bytes) -> tuple:
    """(닫는 </f>, 홑 <f/>) 뒤에 값 없이 칸이 끝나는 자리. p = 이름공간 접두."""
    p = re.escape(p)
    tail = rb"\s*(?:<" + p + rb"v\s*/>|<" + p + rb"v\s*>\s*</" + p + rb"v\s*>)?\s*</" + p + rb"c\s*>"
    return re.compile(rb"</" + p + rb"f\s*>" + tail), re.compile(rb"<" + p + rb"f(?:\s[^<>]*)?/>" + tail)


def uncached_formulas(data: bytes) -> dict:
    """계산 결과가 저장되지 않은 수식 {(행, 열): (본문, 행 차이, 열 차이)}.

    공유 수식의 뒤 칸은 주인의 본문과 주인에서 떨어진 거리다(formula_text 가 그 칸의 글자로 푼다). 나머지는 (0, 0)."""
    head = _SHEET_DATA.search(data)
    if head is None:
        return {}
    p = head.group(1)
    end = data.rfind(b"</" + p + b"sheetData")
    if end < 0 or data.find(b"<" + p + b"f", head.end(), end) < 0:
        return {}
    try:
        return _scan_uncached(data, p, head.end(), end)
    except _Irregular:
        return _formulas(data, lambda el: el.get("t") != "str" and not _child(el, "v")
                         and not any(_local(ch) == "is" for ch in el))


def _scan_uncached(data, p, begin, end) -> dict:
    out, followers = {}, {}
    closed, single = _blank_formula_res(p)
    for m, own in ((m, own) for pat, own in ((closed, False), (single, True))
                   for m in pat.finditer(data, begin, end)):
        f_at = m.start() if own else data.rfind(b"<", 0, m.start())
        c_at = data.rfind(b"<", 0, f_at)
        cell = _TAG_C.match(data, c_at)
        if cell is not None and _IS_STR.search(cell.group(1)):
            continue
        f = _TAG_F.match(data, f_at)
        if cell is None or f is None or data[cell.end():f_at].strip():
            raise _Irregular
        pos = _pos(cell.group(1))
        body = b"" if own else data[f.end():m.start()]
        if not body and _SHARED.search(f.group(1)):
            si = _SI.search(f.group(1))
            if si is None:
                raise _Irregular
            followers[pos] = si.group(1)
        else:
            out[pos] = (_text(body), 0, 0)
    if followers:
        masters = _shared_masters(data, begin, end)
        for pos, si in followers.items():
            body, r, c = masters.get(si, ("", *pos))
            out[pos] = (body, pos[0] - r, pos[1] - c)
    return out


def array_ranges(data: bytes) -> list:
    """여러 칸을 채우는 배열 수식 [(첫 행, 첫 열, 끝 행, 끝 열)] — 예전 배열 수식 · 동적 배열 · 데이터 표(TABLE).

    Excel 은 파일을 열 때 이 범위를 첫 칸의 수식으로 다시 채운다. 한 칸짜리는 보통 수식과 같아 넣지 않는다."""
    if b"array" not in data and b"dataTable" not in data:
        return []
    out = []
    for m in _TAG_F.finditer(data):
        at = _SPAN.search(m.group(1)) if _ARRAY.search(m.group(1)) else None
        if at is not None:
            c1, c2 = sorted((_col(at.group(1)), _col(at.group(3))))
            r1, r2 = sorted((int(at.group(2)) - 1, int(at.group(4)) - 1))
            if (r1, c1) != (r2, c2):
                out.append((r1, c1, r2, c2))
    return out


def _shared_masters(data, begin, end) -> dict:
    """공유 번호 → (본문, 주인 행, 주인 열)."""
    out = {}
    for m in _TAG_F.finditer(data, begin, end):
        if m.group(2) or not _SHARED.search(m.group(1)):
            continue
        body = data[m.end():data.find(b"<", m.end())]
        si, cell = _SI.search(m.group(1)), _TAG_C.match(data, data.rfind(b"<", 0, m.start()))
        if body and si is not None:
            if cell is None:
                raise _Irregular
            out[si.group(1)] = (_text(body), *_pos(cell.group(1)))
    return out


_CHUNK = 1 << 19


@functools.lru_cache(maxsize=8)
def _cell_res(p: bytes) -> tuple:
    """(수식이 있는 칸, 글자 칸) — 좌표가 첫 속성인 보통 모양만 찾는다. p = 이름공간 접두."""
    p = re.escape(p)
    head = rb"<" + p + rb'c r="([A-Za-z]{1,3})(\d{1,7})"'
    return (re.compile(head + rb"[^>]*>\s*<" + p + rb"f([^>]*?)(?:/>|>([^<]*)</" + p + rb"f\s*>)"),
            re.compile(head + rb'[^>]*?\st="(?:s|str|inlineStr)"'))


def formulas_and_texts(data: bytes, step=lambda _n: None) -> tuple:
    """시트의 모든 수식과 글자 칸 → ({(행, 열): (본문, 행 차이, 열 차이)}, {행: 글자 칸이 있는 열들의 비트}).

    수식의 모양은 uncached_formulas 와 같고, 배열 수식과 데이터 표의 본문은 ARRAY 로 시작한다. 512KB 마다 step(지금까지 찾은 수식 수)를 부른다 — 예외를 던지면 거기서
    멈춘다."""
    head = _SHEET_DATA.search(data)
    end = data.rfind(b"</" + head.group(1) + b"sheetData") if head is not None else -1
    if end < 0:
        return {}, {}
    try:
        return _scan_cells(data, head.group(1), head.end(), end, step)
    except _Irregular:
        step(0)
        texts = {}
        for r, c, el in _cells(data):
            if el.get("t") in ("s", "str", "inlineStr"):
                texts[r] = texts.get(r, 0) | 1 << c
        return _formulas(data, lambda _el: True, arrays=True), texts


def hidden_rows(data: bytes) -> list:
    return [int(r) - 1 for r in _HIDDEN_ROW.findall(data)] if b"hidden" in data else []


def _array_body(attrs: bytes, body: bytes) -> str:
    """배열 수식의 본문. 데이터 표는 본문이 없어 Excel 이 보여 주는 TABLE(행 입력 셀, 열 입력 셀) 로 적는다."""
    if b"dataTable" not in attrs:
        return ARRAY + _text(body or b"")
    at = dict(_INPUT.findall(attrs))
    r1, r2 = (re.sub(r"([A-Za-z]+)(\d+)", r"$\1$\2", at.get(k, b"").decode()) for k in (b"r1", b"r2"))
    on = (b"1", b"true")
    if at.get(b"dt2D") not in on:
        r1, r2 = (r1, "") if at.get(b"dtr") in on else ("", r1)
    return f"{ARRAY}TABLE({r1},{r2})"


def _scan_cells(data, p, pos, end, step) -> tuple:
    formulas, masters, followers, texts, bits = {}, {}, {}, {}, {}
    f_cell, t_cell = _cell_res(p)
    cell, f_tag, row_end = b"<" + p + b"c", b"<" + p + b"f", b"</" + p + b"row>"
    while pos < end:
        step(len(formulas) + len(followers))
        stop = data.find(row_end, min(pos + _CHUNK, end), end)
        stop = end if stop < 0 else stop
        if (data.count(cell + b' r="', pos, stop) != sum(data.count(cell + ch, pos, stop)
                                                         for ch in (b" ", b">", b"/", b"\t", b"\n", b"\r"))
                or data.find(b"<!", pos, stop) >= 0):
            raise _Irregular
        if data.find(f_tag, pos, stop) >= 0:
            for letters, r, attrs, body in f_cell.findall(data, pos, stop):
                at = (int(r) - 1, _col(letters))
                if attrs and _ARRAY.search(attrs):
                    formulas[at] = (_array_body(attrs, body), 0, 0)
                    continue
                if _SHARED.search(attrs):
                    si = _SI.search(attrs)
                    if si is None:
                        raise _Irregular
                    if not body:
                        followers[at] = si.group(1)
                        continue
                    masters[si.group(1)] = (_text(body), *at)
                formulas[at] = (_text(body), 0, 0)
        for letters, r in t_cell.findall(data, pos, stop):
            bit = bits.get(letters)
            if bit is None:
                bit = bits[letters] = 1 << _col(letters)
            r = int(r) - 1
            texts[r] = texts.get(r, 0) | bit
        pos = stop + 1
    for at, si in followers.items():
        body, r, c = masters.get(si, ("", *at))
        formulas[at] = (body, at[0] - r, at[1] - c)
    return formulas, texts


def formula_text(pos: tuple, formula: tuple) -> str:
    """uncached_formulas 의 값 하나 → 그 칸의 수식 글자('=' 없이)."""
    body, dr, dc = formula
    if not (body and (dr or dc)):
        return body
    from openpyxl.formula.translate import Translator
    from .colref import get_column_letter

    def ref(r, c):
        return f"{get_column_letter(c + 1)}{r + 1}"
    try:
        return Translator("=" + body, origin=ref(pos[0] - dr, pos[1] - dc)).translate_formula(ref(*pos))[1:]
    except Exception:  # noqa: BLE001 - 풀 수 없는 수식은 본문과 거리로 견준다
        return f"{body}@{dr},{dc}"


def formulas_at(data: bytes, wanted) -> dict:
    """그 자리의 수식 {(행, 열): 수식 글자} — 결과가 있든 없든. 수식이 없는 칸은 넣지 않는다."""
    wanted = set(wanted)
    found = _formulas(data, lambda _el: True, wanted)
    return {pos: formula_text(pos, f) for pos, f in found.items()}


# ── XML 로 읽기 ──────────────────────────────────────────────────────────────

def _local(el) -> str:
    return el.tag.rpartition("}")[2] if isinstance(el.tag, str) else ""


def _child(el, name) -> str:
    return next((ch.text or "" for ch in el if _local(ch) == name), "")


def _cells(data):
    """시트의 모든 칸 (행, 열, <c>) — 좌표가 없는 행 · 칸은 calamine 처럼 앞에서부터 센다."""
    from lxml import etree
    r = 0
    for _event, row in etree.iterparse(io.BytesIO(data), tag="{*}row", huge_tree=True):
        if _local(row.getparent()) != "sheetData":
            continue
        r = int(row.get("r")) - 1 if (row.get("r") or "").isdigit() else r
        c = 0
        for el in row:
            if _local(el) != "c":
                continue
            m = re.match(rb"([A-Za-z]{1,3})(\d+)$", (el.get("r") or "").encode())
            pos = (int(m.group(2)) - 1, _col(m.group(1))) if m else (r, c)
            yield (*pos, el)
            c = pos[1] + 1
        r += 1
        row.clear()                             # 다 본 행은 버린다 — 큰 시트를 통째로 들면 XML 의 수십 배를 쓴다
        while row.getprevious() is not None:
            del row.getparent()[0]


def _formulas(data, keep, wanted=None, arrays=False) -> dict:
    out, masters, followers = {}, {}, {}
    for r, c, el in _cells(data):
        f = next((ch for ch in el if _local(ch) == "f"), None)
        if f is None:
            continue
        body, si = f.text or "", f.get("si") if f.get("t") == "shared" else None
        if arrays and f.get("t") in ("array", "dataTable"):
            attrs = "".join(f' {k}="{v}"' for k, v in f.attrib.items()).encode()
            body = _array_body(attrs, html.escape(body).encode())
        if body and si is not None:
            masters[si] = (body, r, c)
        if (wanted is not None and (r, c) not in wanted) or not keep(el):
            continue
        if not body and si is not None:
            followers[(r, c)] = si
        else:
            out[(r, c)] = (body, 0, 0)
    for (r, c), si in followers.items():
        body, mr, mc = masters.get(si, ("", r, c))
        out[(r, c)] = (body, r - mr, c - mc)
    return out
