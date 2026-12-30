"""셀 종류를 XML 로 읽을 수 없는 소스(.xls · .xlsb · CSV · JSON · DataTable)의 값을 .xlsx 에 쓸 종류로 정한다.

병합 값은 화면에 보이는 글자로 넘어온다. 소스가 .xlsx 면 저장기가 소스 칸의 종류를 그대로 옮기지만
(xlsx_writer._prepare_source_kinds), 나머지 형식은 짐작할 근거가 없어 날짜와 참거짓이 글자로 저장됐다 —
받는 파일에서 정렬 · 필터 · 날짜 계산이 되지 않는데 화면 글자는 같아 다시 비교해도 드러나지 않았다.
"""
import bisect
import datetime
import io
import os
import re
import zipfile
from copy import deepcopy

from lxml import etree

from .colref import column_index_from_string, get_column_letter
from .loaders import EXCEL_EXTS, _cell_to_str, load_typed_rows
from .logutil import log
from .xlsx_writer import (_COL_RE, _DATE1904_DELTA, _NS, _append_slot, _cell_has_value, _cell_parts,
                          _format_has_date_part, _inline_text, _is_numeric, _style_no, _StyleMerger)

_NO_TYPE = object()          # 소스에 셀 종류가 없다(글자만 있다)
# 로더가 날짜 · 시각 · 기간을 보여 주는 모양(파이썬 str 그대로)
_SHOWN_DATE_RE = re.compile(r"\d{4}-\d\d-\d\d(?: \d\d:\d\d:\d\d(?:\.\d{6})?)?"
                            r"|(?:(-?\d+) days?, )?(\d{1,2}):(\d\d):(\d\d)(?:\.(\d{6}))?")
# 날짜 서식이 없는 칸에 날짜를 쓸 때의 내장 표시 형식 — 날짜 · 시각 · 기간, 날짜시각은 22
_DEFAULT_FORMATS = {"date": 14, "time": 21, "span": 46}
_DATETIME_FORMAT = 22
_TEXT_FORMAT = 49            # '@' — 받는 파일이 글자로 정해 둔 칸


def _is_ooxml_workbook(path) -> bool:
    try:
        with zipfile.ZipFile(path) as z:
            return "xl/workbook.xml" in z.namelist()
    except (OSError, zipfile.BadZipFile):
        return False


def loose_values(src_path, src_sheet_name, patch_style_src, insert_rows):
    """소스 통합문서의 XML 이 없는 칸들의 소스 값 — ({대상 좌표: 값}, [새 행마다 {열: 값}]). 없으면 None.

    .xls · .xlsb 는 원래 종류의 값(날짜 · 참거짓 · 숫자 · 글자), CSV · JSON 등은 _NO_TYPE 이다."""
    multi = isinstance(src_path, dict)
    grids: dict = {}
    for tag, (path, sheet) in (src_path.items() if multi else [(None, (src_path, src_sheet_name))]):
        if not path or _is_ooxml_workbook(path):
            continue
        grids[tag] = []
        if os.path.splitext(path)[1].lower() in EXCEL_EXTS:
            try:
                grids[tag] = load_typed_rows(path, sheet)
            except Exception:
                log.warning("소스 칸 종류를 읽지 못했습니다(글자로 짐작해 씁니다): %s", path, exc_info=True)
    if not grids:
        return None

    def values(pairs):
        out = {}
        for key, sref in pairs:
            tag, ref = sref if isinstance(sref, tuple) else (None, sref)
            grid = grids.get(tag)
            if grid == [] and ref:
                out[key] = _NO_TYPE
                continue
            m = _COL_RE.match(ref) if ref and grid is not None else None
            if m is None:
                continue
            r, c = int(m.group(2)) - 1, column_index_from_string(m.group(1)) - 1
            out[key] = grid[r][c] if r < len(grid) and c < len(grid[r]) else _NO_TYPE
        return out
    return (values((patch_style_src or {}).items()),
            [values((c[0], c[2]) for c in cells if len(c) > 2) for cells in (insert_rows or ())])


def _date_serial(value, is_1904: bool):
    """날짜 · 시각 · 기간 → 그 날짜 체계의 일련번호 글자. 그 체계에 없는 날짜면 None."""
    if isinstance(value, datetime.timedelta):
        f = value / datetime.timedelta(days=1)
    else:
        n, part = 0, 0.0
        if not isinstance(value, datetime.time):
            n = value.toordinal() - datetime.date(1899, 12, 30).toordinal()
            if is_1904:
                n -= _DATE1904_DELTA
            elif n < 61:
                n -= 1                   # Excel 은 1900-02-29 가 있다고 센다
            if n < (0 if is_1904 else 1):
                return None
        if not isinstance(value, datetime.date) or isinstance(value, datetime.datetime):
            part = (value.hour * 3600 + value.minute * 60 + value.second + value.microsecond / 1e6) / 86400
            if n and not part:
                part = 1e-9              # 로더가 자정을 시각까지 보였다 = 소스 값에 1ms 미만의 끝수가 있다
        f = n + part
    return str(int(f)) if f == int(f) else repr(f)


def _date_look(value) -> str:
    """그 값에 맞는 표시 형식의 갈래 — 'date'(날짜 · 날짜시각) · 'time' · 'span'(기간)."""
    if isinstance(value, datetime.timedelta):
        return "span"
    return "time" if isinstance(value, datetime.time) else "date"


def _parse_shown(text: str) -> dict:
    """로더가 보여 주는 모양 그대로인 글자 → {갈래: 값}. '10:30:00' 은 시각으로도 기간으로도 읽힌다."""
    m = _SHOWN_DATE_RE.fullmatch(text)
    if m is None:
        return {}
    found = []
    try:
        if m.group(2) is None:
            found.append(datetime.date.fromisoformat(text) if len(text) == 10
                         else datetime.datetime.fromisoformat(text))
        else:
            days, h, mi, sec, us = (int(x or 0) for x in m.groups())
            found.append(datetime.timedelta(days, h * 3600 + mi * 60 + sec, us))
            if m.group(1) is None:
                found.append(datetime.time(h, mi, sec, us))
    except (ValueError, OverflowError):
        pass
    # 자정 날짜시각은 로더가 날짜만 보인다 — 옮기면 화면의 글자와 달라진다
    return {_date_look(v): v for v in found
            if str(v) == text and not (isinstance(v, datetime.datetime) and v.time() == datetime.time())}


def _shown_values(styles_xml: bytes, is_1904: bool, cells) -> list:
    """(저장값, 서식 번호)들을 그 서식 정의로 썼을 때 **로더가 읽는 값**. 한 칸짜리 행들의 통합문서를 메모리에
    만들어 비교와 같은 도구로 읽는다 — 서식 판정 규칙을 따로 베껴 두지 않는다. 못 읽으면 None 들."""
    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        z.writestr("[Content_Types].xml",
                   '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
        z.writestr("xl/workbook.xml",
                   f'<workbook xmlns="{_NS}" xmlns:r="{rel}"><workbookPr date1904="{int(is_1904)}"/>'
                   '<sheets><sheet name="S" sheetId="1" r:id="r1"/></sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels",
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   f'<Relationship Id="r1" Type="{rel}/worksheet" Target="worksheets/sheet1.xml"/>'
                   f'<Relationship Id="r2" Type="{rel}/styles" Target="styles.xml"/></Relationships>')
        z.writestr("xl/styles.xml", styles_xml)
        z.writestr("xl/worksheets/sheet1.xml", f'<worksheet xmlns="{_NS}"><sheetData>' + "".join(
            f'<row r="{i}"><c r="A{i}" s="{s}"><v>{raw}</v></c></row>'
            for i, (raw, s) in enumerate(cells, 1)) + "</sheetData></worksheet>")
    buf.seek(0)
    try:
        rows = load_typed_rows(buf)
        if len(rows) == len(cells):
            return [r[0] for r in rows]
    except Exception:
        log.warning("표시 형식을 확인하지 못했습니다(날짜를 글자로 씁니다)", exc_info=True)
    return [None] * len(cells)


def _column_of(c_el) -> int:
    m = _COL_RE.match(c_el.get("r", ""))
    return column_index_from_string(m.group(1)) if m else 0


def _looks_typed(text: str) -> bool:
    """날짜 · 시각 · 기간 · 참거짓으로 읽힐 수 있는 글자인가."""
    return text in ("true", "false") or _SHOWN_DATE_RE.fullmatch(text) is not None


class LooseTyper:
    """loose_values 의 칸마다 쓸 종류와 서식 번호를 정한다.

    · .xls · .xlsb — 소스 값의 종류 그대로. 날짜를 받는 칸에 맞는 날짜 서식이 없으면 표시 형식만 바꾼다
      (없으면 일련번호가 보인다). 숫자를 받는 칸이 날짜 서식이면 '일반' 으로 바꾼다.
    · CSV · JSON 등 — 받는 칸이 날짜 서식이거나 논리값이면 그 종류로. 받는 칸이 비었거나 낱말('미정')이거나
      새 행이면 그 열에서 가장 가까운 값 있는 칸을 본다(낱말과 오류값은 열의 종류를 말해 주지 않아 건너뛴다).
      '텍스트' 표시 형식의 칸은 늘 글자다. 로더가 보여 주는 모양 그대로인 글자만 바꾸고 나머지는 글자로 둔다.
    로더로 되읽어 같은 글자가 나오는 날짜만 날짜로 쓴다 — 아니면 저장 검증이 저장 전체를 막는다.
    """

    def __init__(self, values, styles_xml, is_1904: bool, shared_strings=lambda: None):
        """shared_strings: 받는 파일의 공유 문자열 목록(또는 None)을 읽는 함수 — 필요할 때 한 번만 부른다."""
        self._patch_values, self._insert_values = values
        self._shared_strings, self._sst = shared_strings, None
        self._is_1904 = is_1904
        self._merger = self._xfs = None
        self._formats: list = []         # 서식 번호 → (표시 형식 번호, 갈래)
        self._sheetdata = None
        self._cells: dict = {}           # 읽어 둔 열(_column)
        self._styled: dict = {}
        if styles_xml:
            root = etree.fromstring(styles_xml)
            self._root, self._merger = root, _StyleMerger(root, root)
            self._xfs = self._merger.dst_cellxfs
            self._formats = self._read_formats(styles_xml)

    @property
    def modified(self) -> bool:
        return self._merger is not None and self._merger.modified

    def styles_bytes(self) -> bytes:
        return etree.tostring(self._root, xml_declaration=True, encoding="UTF-8", standalone=True)

    def _read_formats(self, styles_xml) -> list:
        from openpyxl.styles.numbers import BUILTIN_FORMATS
        out = []
        for xf, v in zip(self._xfs, _shown_values(
                styles_xml, self._is_1904, [("30000.5", i) for i in range(len(self._xfs))])):
            fid = _style_no(xf.get("numFmtId")) or 0
            look = None
            if isinstance(v, datetime.timedelta):
                look = "span"
            elif isinstance(v, datetime.date):
                code = self._merger.src_numfmt_code.get(fid, BUILTIN_FORMATS.get(fid, ""))
                look = "date" if _format_has_date_part(code) else "time"
            out.append((fid, look))
        return out

    def _format(self, s: int) -> tuple:
        return self._formats[s] if 0 <= s < len(self._formats) else (0, None)

    def _with_format(self, s: int, fid: int):
        """서식 s 에서 표시 형식만 바꾼 서식 번호(글꼴 · 채우기 · 테두리는 그대로)."""
        if self._merger is None:
            return None
        if (s, fid) not in self._styled:
            if not len(self._xfs):       # 0 번은 서식 없는 칸들의 기본 서식이다 — 날짜로 만들지 않는다
                etree.SubElement(self._xfs, f"{{{_NS}}}xf").set("numFmtId", "0")
            xf = deepcopy(self._xfs[s if 0 <= s < len(self._xfs) else 0])
            xf.set("numFmtId", str(fid))
            xf.set("applyNumberFormat", "1")
            self._merger._dedup_append(xf, self._xfs, self._merger._idx_cellxfs, self._styled, (s, fid))
        return self._styled[(s, fid)]

    def _column(self, letters: str) -> list:
        """그 열의 종류를 말해 주는 칸들 [(행, 논리값인가, 서식 번호)] — 시트를 고치기 전에 읽어 둔 것."""
        cells = self._cells.get(letters)
        if cells is None:
            col = column_index_from_string(letters)
            cells = self._cells[letters] = []
            for row_el in self._sheetdata if self._sheetdata is not None else ():
                # 칸은 열 순서다 — 빈틈없는 행이면 자리가 곧 열 번호이고, 아니면 앞쪽을 이분 탐색한다
                lo, hi = 0, min(col, len(row_el))
                c_el = row_el[hi - 1] if hi else None
                if c_el is not None and _column_of(c_el) != col:
                    while lo < hi:
                        mid = (lo + hi) // 2
                        lo, hi = (mid + 1, hi) if _column_of(row_el[mid]) < col else (lo, mid)
                    c_el = row_el[lo] if lo < len(row_el) and _column_of(row_el[lo]) == col else None
                if c_el is None or not _cell_has_value(c_el):
                    continue
                s = _style_no(c_el.get("s")) or 0
                if self._format(s)[1] or not self._is_plain_word(c_el):
                    cells.append((int(row_el.get("r", 0)), c_el.get("t") == "b", s))
        return cells

    def _is_plain_word(self, c_el) -> bool:
        """날짜 · 참거짓으로도 숫자로도 읽히지 않는 글자(머리글 · '미정' · '합계')나 오류값인가."""
        t = c_el.get("t")
        if t not in ("s", "str", "inlineStr", "e"):
            return False
        v_el, _f, is_el = _cell_parts(c_el)
        text = _inline_text(is_el) if is_el is not None else (v_el.text or "") if v_el is not None else ""
        if t == "s":
            if self._sst is None:
                self._sst = self._shared_strings() or []
            try:
                text = self._sst[int(text)]
            except (ValueError, IndexError):
                return False
        return t == "e" or not (_looks_typed(text) or _is_numeric(text))

    def _near(self, letters: str, row) -> list:
        """그 열에서 row 바로 위 · 아래의 칸(논리값인가, 서식 번호). row=None 이면 마지막 칸."""
        cells = self._column(letters)
        if row is None:
            return [c[1:] for c in cells[-1:]]
        i = bisect.bisect_left(cells, (row,))
        j = i + (i < len(cells) and cells[i][0] == row)
        return [c[1:] for c in cells[max(i - 1, 0):i] + cells[j:j + 1]]

    def _near_format(self, near, look):
        return next((fid for fid, lk in (self._format(s) for _b, s in near) if lk == look), None)

    def _decide(self, text: str, value, c_el, letters: str, row):
        """(종류, 서식 번호 | None) — 종류가 None 이면 글자만 보고 짐작한다(_set_cell_value)."""
        base = (_style_no(c_el.get("s")) or 0) if c_el is not None else 0
        own = self._format(base)[1]
        if value is not _NO_TYPE and _cell_to_str(value) != text:
            value = _NO_TYPE
        if value is _NO_TYPE and not _looks_typed(text):      # 대부분의 칸 — 날짜 서식 칸의 숫자만 고칠 것이 있다
            return (("n", text), self._with_format(base, 0)) if own and _is_numeric(text) else (None, None)
        if isinstance(value, str):
            return ("s", None), None
        if isinstance(value, bool):
            return ("b", "1" if value else "0"), None
        if isinstance(value, (int, float)):
            return ("n", text), (self._with_format(base, 0) if own else None)
        if value is not _NO_TYPE:                             # .xls · .xlsb 의 날짜 · 시각 · 기간
            look = _date_look(value)
            style = base
            if own != look:
                fid = self._near_format(self._near(letters, row), look)
                if fid is None:
                    fid = _DATETIME_FORMAT if isinstance(value, datetime.datetime) else _DEFAULT_FORMATS[look]
                style = self._with_format(base, fid)
            return self._dated(value, style)
        settled = self._format(base)[0] == _TEXT_FORMAT or (
            c_el is not None and _cell_has_value(c_el) and not self._is_plain_word(c_el))
        near = [] if settled else self._near(letters, row)
        if text in ("true", "false"):
            is_bool = (c_el is not None and c_el.get("t") == "b") or any(b for b, _s in near)
            return (("b", "1" if text == "true" else "0") if is_bool else None), None
        shown = _parse_shown(text)
        if own in shown:
            return self._dated(shown[own], base)
        for look, v in shown.items():
            fid = self._near_format(near, look)
            if fid is not None:
                return self._dated(v, self._with_format(base, fid))
        return None, None

    def _dated(self, value, style):
        raw = _date_serial(value, self._is_1904) if style is not None else None
        return (("s", None), None) if raw is None else (("n", raw), style)

    def _checked(self, plans: list) -> list:
        """[(자리, 글자, 종류, 서식)] 중 로더로 되읽어 다른 글자가 되는 날짜는 글자로 바꾼다."""
        pairs = list({(kind[1], s) for _k, text, kind, s in plans
                      if s is not None and kind[0] == "n" and kind[1] != text})
        shown = dict(zip(pairs, _shown_values(self.styles_bytes(), self._is_1904, pairs))) if pairs else {}
        return [(k, ("s", None), None) if (kind[1], s) in shown and _cell_to_str(shown[(kind[1], s)]) != text
                else (k, kind, s) for k, text, kind, s in plans]

    def type_patches(self, sheetdata, existing, patches, insert_rows, kinds, styles) -> tuple:
        """덮어쓸 칸들의 (종류, 서식). 시트를 **고치기 전에** 부른다 — 받는 칸의 원래 종류를 본다."""
        todo = [(ref, patches[ref], v) for ref, v in self._patch_values.items()
                if patches.get(ref) and ref not in (kinds or {})]
        self._sheetdata = sheetdata
        for col in {c[0] for cells in insert_rows for c in cells if _looks_typed(c[1] or "")}:
            self._column(get_column_letter(col + 1))
        plans = []
        for ref, text, value in todo:
            m = _COL_RE.match(ref)
            kind, s = self._decide(text, value, existing.get(ref), m.group(1), int(m.group(2)))
            if kind is not None:
                plans.append((ref, text, kind, s))
        self._sheetdata = None
        kinds, styles = dict(kinds or {}), dict(styles or {})     # 표 머리글(글자)은 이미 정해져 있다
        for ref, kind, s in self._checked(plans):
            kinds[ref] = kind
            if s is not None:
                styles[ref] = s
        return kinds, styles

    def type_inserts(self, sheetdata, insert_rows, insert_kinds, floor=0) -> tuple:
        """새 행들의 (행, 종류). 붙일 자리에 서식만 있는 칸이 있으면 그 서식에서 표시 형식만 바꾼다."""
        by_num, first = _append_slot(sheetdata, insert_rows, floor)
        plans = []
        for i, cells in enumerate(insert_rows):
            row_el = by_num.get(first + i)
            there = {} if row_el is None else {
                m.group(1): c for c in row_el if (m := _COL_RE.match(c.get("r", "")))}
            for j, cell in enumerate(cells):
                if not cell[1] or cell[0] not in self._insert_values[i]:
                    continue
                letters = get_column_letter(cell[0] + 1)
                kind, s = self._decide(cell[1], self._insert_values[i][cell[0]], there.get(letters), letters, None)
                if kind is not None:
                    plans.append(((i, j), cell[1], kind, s))
        rows = [list(cells) for cells in insert_rows]
        kinds = [dict(k) for k in insert_kinds]
        for (i, j), kind, s in self._checked(plans):
            col, val = rows[i][j][:2]
            kinds[i][col] = kind
            if s is not None:
                rows[i][j] = (col, val, s)
        return rows, kinds
