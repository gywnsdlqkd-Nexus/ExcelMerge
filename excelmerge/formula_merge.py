# -*- coding: utf-8 -*-
"""'수식 포함' 저장 — 가져오는 셀이 수식이면 계산된 값과 함께 수식도 쓴다(Qt 없음).

순서가 전부다.
  1. FormulaPlan : 쓰기 전에 '어느 소스 칸 → 어느 받는 칸' 과 행 · 열의 짝을 적어 둔다. 저장 엔진에는 자리만 알린다
                   (slots) — 두 파일의 수식이 같은 칸은 수식을 지우지 않고, 결과가 빈 수식의 칸은 비우지 않는다.
  2. 값 저장     : 지금의 저장 엔진 그대로다. 행 삭제 · 새 행의 자리 · 표 · 이름 정의가 여기서 모두 정해진다.
  3. finish      : 통합문서의 **모든 시트를 쓴 뒤 한 번**, 마지막 좌표로 수식을 옮겨 쓴다(formula_move). 그래서 어떤
                   수식도 다시 밀리지 않고, 시트를 쓴 순서와 관계없이 다른 시트의 옮긴 행을 가리킬 수 있다.

옮길 수 없는 수식은 값으로 남기고 이유를 센다. 옮겼지만 참조하는 값이 소스와 달라 Excel 이 다시 계산하면 결과가
달라질 수 있는 것도 센다. 저장된 결과(<v>)는 언제나 화면에서 병합한 값이다.
"""
import bisect
import re
import zipfile
from collections import namedtuple

from lxml import etree

from . import cell_scan, formula_move as fm, loaders, ooxml, row_shift, value_notes
from . import xlsx_writer as xw
from .constants import ErrorText
from .logutil import log
from .merge_notes import FormulaNote, FormulaResult

# show = 화면 (행, 열), src · tgt = 소스 · 받는 파일의 (행, 열)(1부터, 새 행이면 받는 행은 None), new = 몇 번째 새 행인가,
# only = 값은 같고 수식만 다른 칸, same = 받는 칸의 수식이 같은 식, empty = 보이는 결과가 없음,
# loss = 값으로 두면 받는 파일의 값이 무엇으로 덮이나(1 빈 셀 · 2 오류 값 · 0 그 밖)
Cell = namedtuple("Cell", "show tag src tgt new only same empty loss")
Table = namedtuple("Table", "sheet first last cols totals", defaults=(True,))     # 본문의 첫 행 · 끝 행, {열 이름: 열 번호}
# finish 의 결과. blank = 옮기지 못했고 저장된 결과도 없어 빈 셀이 된 [(시트, 화면 칸, 칸 이름)], closed = 수식을 쓰거나 값으로
# 둔 {(시트, 좌표)}, written = 수식을 썼나, manual = 그 통합문서가 수동 계산이다,
# alone · as_is = 값은 같고 수식만 다른 칸 가운데 수식을 쓴 수 · 이미 같아 쓸 것이 없던 수
Done = namedtuple("Done", "result blank closed written manual alone as_is",
                  defaults=(FormulaResult(), (), frozenset(), False, False, 0, 0))
# 옮겨 적을 수 없을 뿐 두 파일에 같은 식이 있으면 받는 파일의 것을 그대로 두어도 되는 이유들
_ALIKE = frozenset((fm.KIND, fm.PLACE, fm.FUNCTION, fm.BOOK, fm.NAME, fm.TABLE, fm.SHEET))
_LIKE_NUMBER = re.compile(r"\s*[-+(]?[.\d]|(?:true|false)$", re.I).match     # 글자가 아닐 수도 있는 값
SPREAD = 50                                              # 다시 계산하면 달라질 수 있는 수식을 따라가는 횟수의 상한


def _formulas(path, sheet) -> tuple:
    data = loaders._sheet_xml(path, sheet) if path else None      # .xlsx · .xlsm 이 아니면 None
    return cell_scan.formulas_and_texts(data) if data else ({}, {})


def _is_array(formula) -> bool:
    return formula[0].startswith(cell_scan.ARRAY)


def _bare(formula) -> tuple:
    return (formula[0].lstrip(cell_scan.ARRAY), *formula[1:])


def shown(formula) -> str:
    """알림에 적을 수식 글자."""
    text = fm.render(_bare(formula)) or formula[0].lstrip(cell_scan.ARRAY)
    return "{=" + text + "}" if _is_array(formula) else "=" + text


class FormulaPlan:
    """한 시트의 저장에서 수식이 들어갈 칸과 행 · 열의 짝. 값을 쓰기 전에 만든다.

    sheet · path = 받는 시트와 파일, tgt = 메타에서 받는 파일의 자리.
    sources = {태그: (메타에서 그 파일의 자리, 경로, 시트)} — 2파일은 태그 None 하나.
    cells   = [(화면 행, 화면 열, 태그, 받는 칸의 값(새 행이면 None), 병합할 값)] — 새 행의 칸도 모두 든다.
    inserts = 새로 붙는 화면 행들(붙는 순서), key_row = 머리글 행(0부터, 없으면 -1).
    sure    = 행 · 열의 짝이 확실한가. 아니면 이 시트의 수식은 모두 값으로 둔다."""

    def __init__(self, sheet, path, row_meta, col_meta, width, tgt, sources, cells, inserts=(), key_row=-1, sure=True):
        self.sheet, self.path, self.tgt, self.sources = sheet, path, tgt, sources
        self.row_meta, self.col_meta = row_meta, col_meta or [(c,) * 3 for c in range(width)]
        self.new = {r: i for i, r in enumerate(inserts)}
        self.key_row, self.sure = key_row, sure
        self.cells: list = []
        self.formulas, self.now = {}, {}
        found = [c for c in cells if self._place(*c[:3])]
        if found:
            self.formulas = {tag: _formulas(p, s) for tag, (_i, p, s) in sources.items()}
            self.now = _formulas(path, sheet)[0]
            self._add(found)

    def _place(self, r, c, tag) -> bool:
        i, t = self.sources[tag][0], self.tgt
        return (self.row_meta[r][i] is not None and self.col_meta[c][i] is not None and self.col_meta[c][t] is not None
                and (self.row_meta[r][t] is not None or r in self.new))

    def _add(self, cells) -> None:
        same = {}
        for r, c, tag, old, value in cells:
            i, t = self.sources[tag][0], self.tgt
            src = self.row_meta[r][i], self.col_meta[c][i]
            f = self.formulas[tag][0].get(src)
            if f is None:
                continue
            row, col = self.row_meta[r][t], self.col_meta[c][t]
            now = self.now.get((row, col)) if row is not None else None
            if now is not None and tag not in same:
                _i, p, s = self.sources[tag]
                same[tag] = value_notes.SameFormula(
                    value_notes._line_map(self.row_meta, i, t), value_notes._line_map(self.col_meta, i, t),
                    value_notes._unchanged_sheets(p, self.path), value_notes._own_prefix(p, s))
            only = row is not None and old == value
            # 짝이 불확실하면 값을 쓰는 칸의 수식은 같아 보여도 남기지 않는다(저장 전 안내와 같게)
            alike = now is not None and (self.sure or only) and same[tag](f, now, src, (row, col))
            loss = (0 if not old else 1 if value == "" else
                    2 if isinstance(value, ErrorText) and not isinstance(old, ErrorText) else 0)
            self.cells.append(Cell((r, c), tag, (src[0] + 1, src[1] + 1), (None if row is None else row + 1, col + 1),
                                   self.new.get(r), only, alike, value == "", loss))

    @property
    def slots(self) -> xw.FormulaSlots:
        """저장 엔진에 알릴 자리(xlsx_writer.FormulaSlots) — 좌표는 쓰기 전의 받는 파일 기준."""
        keep, hold, new = set(), set(), [set() for _ in self.new]
        for c in self.cells:
            if c.new is not None and c.tgt[0] is None:
                if c.empty:
                    new[c.new].add(c.tgt[1] - 1)
            elif not c.only:
                ref = xw._cell_ref(c.tgt[0] - 1, c.tgt[1] - 1)
                if c.same:
                    keep.add(ref)
                elif c.empty:
                    hold.add(ref)
        return xw.FormulaSlots(frozenset(keep), frozenset(hold), tuple(new))

    def kept_arrays(self, arrays) -> list:
        """값을 병합해도 수식이 남는 배열 수식을 뺀 나머지(arrays = cell_scan.array_ranges)."""
        stay = {(c.tgt[0] - 1, c.tgt[1] - 1) for c in self.cells if c.same}
        return [a for a in arrays if a[:2] not in stay]


def open_breaks(breaks, sheet, patches, deleted, keep=frozenset()) -> list:
    """행 삭제로 #REF! 가 된 수식(xlsx_writer 의 breaks) 가운데 이 시트를 쓴 뒤에도 남는 것 — 덮거나 지운 칸은 뺀다.
    "cell" 은 화면에서 볼 수 있는 저장 전의 좌표 그대로 두고, 저장한 뒤의 좌표는 "at" 에 적는다(finish 의 closed 와 견준다)."""
    out, gone = [], sorted(deleted)
    for b in breaks:
        m = xw._COL_RE.match(b["cell"]) if b["sheet"] == sheet and sheet else None
        if m is not None:
            row = xw._shift_row_num(int(m.group(2)), gone, set(deleted))
            if row is None or b["cell"] in patches and b["cell"] not in keep:
                continue
            b = {**b, "at": f"{m.group(1)}{row}"}
        out.append(b)
    return out


def left_breaks(breaks, done) -> list:
    """수식까지 쓴 뒤에도 #REF! 로 남는 것 — 이번에 수식을 쓰거나 값으로 둔 칸은 뺀다."""
    return [b for b in breaks if (b["sheet"], b.get("at", b["cell"])) not in done.closed]


def promote(patches, inserts, plan, call) -> tuple:
    """빈 열 승격(_promote_empty_cols_to_delete)을 부른다 — 결과가 빈 수식이 들어가는 열은 빈 열이 아니다.
    call(patches, 새 행들) → (patches, 지울 행, 지울 열)."""
    slots = plan.slots
    held = {ref for ref in slots.hold | slots.keep if patches.get(ref) == ""}
    rows = [[(col, "0" if val == "" and col in new else val, *rest) for col, val, *rest in cells]
            for cells, new in zip(inserts, slots.hold_new)]
    out, dels, cols = call({ref: "0" if ref in held else v for ref, v in patches.items()}, rows)
    return {ref: "" if ref in held else v for ref, v in out.items()}, dels, cols


# ── 통합문서 ─────────────────────────────────────────────────────────────────

class World:
    """통합문서 하나에서 수식이 가리킬 수 있는 것들 — 시트 · 이름 정의 · 표 · 외부 통합문서."""

    def __init__(self, path):
        self.path, self._grids, self._scans, self._links = path, {}, {}, {}
        self.names, self.tables, self.fixed = {}, {}, {}
        self.sheets, self.books, self.iterates, self.is_1904 = {}, (), False, False
        if not zipfile.is_zipfile(path):
            return
        with zipfile.ZipFile(path) as z:
            if ooxml.WORKBOOK_XML not in z.namelist():   # .xls 안의 테마도 ZIP 이라 is_zipfile 이 참이다. .xlsb 도 여기로 온다
                return
            root = etree.fromstring(z.read(ooxml.WORKBOOK_XML))
            order = [sh.get("name") for sh in root.iter("{*}sheet")]
            self.sheets = {n.casefold(): n for n in order}
            self.is_1904 = xw._workbook_is_1904(z)
            self.books = ooxml.linked_books(z)
            calc = root.find("{*}calcPr")
            self.iterates = calc is not None and calc.get("iterate") in ("1", "true")
            for el in root.iter("{*}definedName"):
                text = (el.text or "").strip()
                if text and "#REF!" not in text and not any(el.get(k) in ("1", "true") for k in ("function", "vbProcedure", "xlm")):
                    at = int(el.get("localSheetId") or -1)
                    self.names[el.get("name").casefold(), order[at] if 0 <= at < len(order) else None] = text
            for name, part in xw._worksheet_parts(z):
                tables = row_shift.read_tables(z, part)
                self.fixed[name] = row_shift.header_refs(tables) | row_shift.total_refs(tables)
                for _rid, _part, root in tables:
                    self._add_table(name, root)

    def _add_table(self, sheet, root) -> None:
        c1, r1, _c2, r2 = row_shift._parse_area(root.get("ref"))
        first = fm.column_index_from_string(c1)
        cols = {row_shift._col_name(c.get("name")).casefold(): first + i
                for i, c in enumerate(root.iter("{*}tableColumn"))}
        self.tables[(root.get("displayName") or root.get("name")).casefold()] = Table(
            sheet, r1 + int(root.get("headerRowCount") or 1), r2 - int(root.get("totalsRowCount") or 0), cols,
            int(root.get("totalsRowCount") or 0) > 0)

    def has_name(self, name, sheet) -> bool:
        return self.name_text(name, sheet) is not None

    def name_text(self, name, sheet):
        name = name.casefold()
        return self.names.get((name, sheet), self.names.get((name, None)))

    def table(self, name):
        return self.tables.get(name.casefold())

    def between(self, first, last) -> list:
        """3D 참조(1월:3월!B2)의 시트들."""
        names = list(self.sheets.values())
        at = [i for i, n in enumerate(names) if n.casefold() in (first.casefold(), last.casefold())]
        if not at:
            raise fm.Refuse(fm.SHEET)
        return names[at[0]:at[-1] + 1]

    def same_sheets(self, other, name) -> bool:
        """3D 참조(1월:3월)가 두 파일에서 같은 시트들을 보나."""
        mine, their = ([n.casefold() for n in w.between(*name.split(":", 1))] for w in (self, other))
        return mine == their

    def scan(self, sheet) -> tuple:
        """그 시트의 (수식들, 글자 칸들)(cell_scan.formulas_and_texts) — 한 번만 훑는다."""
        if sheet not in self._scans:
            self._scans[sheet] = _formulas(self.path, sheet)
        return self._scans[sheet]

    def grid(self, sheet) -> list:
        """시트에 보이는 값들. 글자로 저장된 숫자 등에는 표지를 붙인다(formula_move.TEXT_MARK)."""
        if sheet not in self._grids:
            rows, texts = self._read(sheet) or [], self.scan(sheet)[1]
            marks = {r: [c for c, v in enumerate(rows[r]) if v and _LIKE_NUMBER(v) and bits >> c & 1]
                     for r, bits in texts.items() if r < len(rows)}
            if any(marks.values()):
                rows = list(rows)                        # 읽은 값은 다른 곳과 함께 쓰는 캐시다
                for r, cols in marks.items():
                    if cols:
                        rows[r] = list(rows[r])
                        for c in cols:
                            rows[r][c] = fm.TEXT_MARK + rows[r][c]
            self._grids[sheet] = rows
        return self._grids[sheet]

    def _read(self, sheet):
        return loaders.load_values_any(self.path, sheet_name=sheet)

    def hidden(self, sheet) -> list:
        """숨기거나 필터에 걸러진 행 번호들(1부터)."""
        data = loaders._sheet_xml(self.path, sheet)
        return [r + 1 for r in cell_scan.hidden_rows(data)] if data else []

    def linked(self, n, sheet, area) -> dict:
        """외부 통합문서 n 의 그 범위에 마지막으로 저장된 값들. 연결을 업데이트하지 않고 열면 Excel 은 이 값으로 계산한다."""
        if n not in self._links:
            with zipfile.ZipFile(self.path) as z:
                self._links[n] = ooxml.linked_values(z, n)
        cells, (c1, c2, lo, hi) = self._links[n].get((sheet or "").casefold(), {}), area
        if (c2 - c1 + 1) * (hi - lo + 1) <= len(cells):
            return {(r, c): cells[r, c] for r in range(lo, hi + 1) for c in range(c1, c2 + 1) if (r, c) in cells}
        return {(r, c): v for (r, c), v in cells.items() if lo <= r <= hi and c1 <= c <= c2}

    def values(self, area, skip=()) -> list:
        """(시트, 첫 열, 끝 열, 첫 행, 끝 행) 의 값들. 뒤쪽의 빈 행과 skip 의 행들은 뺀다."""
        name = self.sheets.get(area[0].casefold())
        if name is None:
            return [None]
        out = [list(row[area[1] - 1:area[2]]) for r, row in enumerate(self.grid(name)[area[3] - 1:area[4]], area[3])
               if r not in skip]
        for row in out:
            while row and row[-1] == "":
                row.pop()
        while out and not out[-1]:
            out.pop()
        return out


class Saved(World):
    """값 저장이 끝난 작업 사본 — 검증과 같은 방법으로 읽는다(파이썬 경로, 값 캐시를 함께 쓴다)."""

    def _read(self, sheet):
        return xw._before_values(self.path, sheet)

    def formulas(self, sheet) -> dict:
        """{(행, 열): 수식}(1부터). 자리만 잡아 둔 빈 <f/> 는 뺀다."""
        found = self.__dict__.setdefault("_formulas", {})
        if sheet not in found:
            found[sheet] = {(r + 1, c + 1): f for (r, c), f in self.scan(sheet)[0].items() if f[0]}
        return found[sheet]


# ── 옮기기 ───────────────────────────────────────────────────────────────────

class _Merge:
    """한 통합문서의 저장 — 계획 여럿(시트마다)을 한 번에 본다."""

    def __init__(self, path, plans, moved):
        self.saved, self.plans, self.moved = Saved(path), plans, moved
        self.worlds, self.pairs, self.movers, self._known = {}, {}, {}, {}
        for plan in plans:
            for tag, (_i, p, s) in plan.sources.items():
                if tag not in self.worlds and p:
                    self.worlds[tag] = World(p)
                if p and s and tag in plan.formulas:
                    self.worlds[tag]._scans[s] = plan.formulas[tag]      # 계획을 세울 때 훑어 두었다
        self.here = {(tag, (s or self._first(tag)).casefold()): plan
                     for plan in plans for tag, (_i, p, s) in plan.sources.items() if p}

    def _first(self, tag) -> str:
        return next(iter(self.worlds[tag].sheets.values()), "")

    def sheet_of(self, plan) -> str:
        """받는 시트 이름 — 지정하지 않았으면 저장 엔진이 고른 시트."""
        if plan.sheet:
            return plan.sheet
        with zipfile.ZipFile(self.saved.path) as z:
            return xw._sheet_name_for_path(z, xw._resolve_sheet_path(z, None)) or ""

    def pair_of(self, tag, name) -> fm.Pair:
        key = tag, name.casefold()
        got = self.pairs.get(key)
        if got is None:
            got = self.pairs[key] = self._pair(tag, name)
        if isinstance(got, str):
            raise fm.Refuse(got)
        return got

    def _pair(self, tag, name):
        world, plan = self.worlds[tag], self.here.get((tag, name.casefold()))
        source = world.sheets.get(name.casefold())
        if plan is None:
            target = self.saved.sheets.get(name.casefold())
            if source is None or target is None:
                return fm.SHEET
            return fm.Pair(target, None, None, lambda: world.grid(source), lambda: self.saved.grid(target),
                           hidden=(lambda: world.hidden(source), lambda: self.saved.hidden(target)))
        if not plan.sure:
            return fm.PAIR
        i, t, target = plan.sources[tag][0], plan.tgt, self.sheet_of(plan)
        deleted, added = self.moved.get(plan.sheet) or (set(), [])
        gone, lines, to, only = sorted(deleted), [], {}, []
        for r, m in enumerate(plan.row_meta):
            row = added[plan.new[r]] if r in plan.new else None
            if m[t] is not None:
                row = xw._shift_row_num(m[t] + 1, gone, deleted)
            if m[i] is not None:
                lines.append(m[i] + 1)
                if row:
                    to[m[i] + 1] = row
            elif row:
                only.append(row)
        cols = [(m[i], m[t]) for m in plan.col_meta]
        return fm.Pair(target, fm.LineMap(lines, to, only, head=plan.key_row + 1),
                       fm.ColMap([a + 1 for a, _b in cols if a is not None],
                                 {a + 1: b + 1 for a, b in cols if a is not None and b is not None},
                                 [b + 1 for a, b in cols if a is None and b is not None]),
                       lambda: world.grid(source), lambda: self.saved.grid(target), gone,
                       (lambda: world.hidden(source), lambda: self.saved.hidden(target)))

    def mover(self, plan, tag) -> fm.Mover:
        key = id(plan), tag
        got = self.movers.get(key)
        if got is None:
            world, name = self.worlds[tag], plan.sources[tag][2] or self._first(tag)
            have, books = [b.casefold() for b in self.saved.books], {}
            mine = [b.casefold() for b in world.books]
            for n, b in enumerate(mine, 1):              # 폴더만 다른 연결은 같은 파일로 본다. 이름을 모르거나 겹치면 뺀다
                if b and have.count(b) == mine.count(b) == 1:
                    books[n] = have.index(b) + 1
            got = self.movers[key] = fm.Mover(self.pair_of(tag, name), name, lambda s, tag=tag: self.pair_of(tag, s),
                                              books, self.saved, lambda s: self.saved.same_sheets(world, s))
        return got

    # 다시 계산하면 달라지나 ────────────────────────────────────────────────
    def changed(self, tag, moved) -> bool:
        """참조하는 값이 저장한 뒤에 소스와 다른가."""
        for box in moved.boxes:
            if isinstance(box, fm.Box):
                if box.pair.changed(box.src, box.dst) and not (
                        box.pick and moved.keys and not box.pair.touches(box.src, box.dst, moved.keys)):
                    return True
            elif self._named_changed(tag, box):
                return True
        return False

    def _named_changed(self, tag, box) -> bool:
        key = tag, *box
        got = self._known.get(key)
        if got is None:
            self._known[key] = False                     # 서로를 가리키는 이름에서 맴돌지 않게
            got = self._known[key] = {"name": self._name_changed, "table": self._table_changed,
                                      "book": self._book_changed}[box[0]](tag, *box[1:])
        return got

    def _book_changed(self, tag, n, m, sheet, area) -> bool:
        return self.worlds[tag].linked(n, sheet, area) != self.saved.linked(m, sheet, area)

    def _name_changed(self, tag, name, src_sheet, dst_sheet) -> bool:
        """이름이 가리키는 것이 다른가 — 상수나 수식이면 글자를, 범위 · 표 · 다른 이름이면 그 값을 견준다."""
        texts = self.worlds[tag].name_text(name, src_sheet), self.saved.name_text(name, dst_sheet)
        if None in texts:
            return texts[0] != texts[1]
        a, b = (fm.scan(t) for t in texts)
        if [(x.kind, "" if x.kind == "ref" else x.text) for x in a] != [(x.kind, "" if x.kind == "ref" else x.text) for x in b]:
            return True
        moves = any(x.kind == "func" and fm._plain_name(x.text) in fm._FREE for x in a)
        for x, y in zip(a, b):
            mine, other = x.sheet or src_sheet, y.sheet or dst_sheet
            if x.kind == "name" and self._named_changed(tag, ("name", x.text, mine, other)):
                return True
            if x.kind == "table" and self._named_changed(tag, ("table", *fm.split_table(x.text), 0, 0, True, True)):
                return True
            if x.kind != "ref":
                continue
            if x.book:
                if self._named_changed(tag, ("book", x.book, y.book, mine, fm._area(x.ends))):
                    return True
                continue
            sheets = [(mine, other)]
            if ":" in mine and ":" in other:
                try:
                    if not self.saved.same_sheets(self.worlds[tag], mine):
                        return True
                    sheets = [(s, s) for s in self.saved.between(*mine.split(":", 1))]
                except fm.Refuse:
                    return True
            # OFFSET 이나 $ 없는 참조는 쓰는 셀마다 다른 칸을 본다 — 그 시트 전체를 견준다
            free = moves or any(col and not fc or row and not fr for e in (x.ends, y.ends) for fc, col, fr, row in e)
            areas = [(1, fm.MAX_COL, 1, fm.MAX_ROW)] * 2 if free else [fm._area(x.ends), fm._area(y.ends)]
            if any(self.worlds[tag].values((s, *areas[0])) != self.saved.values((t, *areas[1])) for s, t in sheets):
                return True
        return False

    def _table_changed(self, tag, name, spec, src_row, dst_row, order, visible) -> bool:
        tables = self.worlds[tag].table(name), self.saved.table(name)
        if None in tables:
            return True
        found = []
        for world, table, row in zip((self.worlds[tag], self.saved), tables, (src_row, dst_row)):
            cols = [table.cols.get(c.casefold()) for c in fm.table_columns(spec)] or list(table.cols.values())
            if None in cols:
                return True
            if "]:[" in spec.replace(" ", ""):
                cols = range(min(cols), max(cols) + 1)
            first, last = (row, row) if fm.this_row(spec) else (table.first, table.last)
            skip = frozenset(world.hidden(table.sheet)) if visible else ()
            values = [world.values((table.sheet, c, c, first, last), skip) for c in cols]
            found.append(values if order else [sorted(v) for v in values])     # 새 행은 받는 표의 끝에 붙는다
        return found[0] != found[1]


class _Flags:
    """다시 계산하면 달라질 수 있는 칸들 — 범위 안에 있는지 빨리 찾는다."""

    def __init__(self):
        self.cols: dict = {}

    def add(self, cells) -> None:
        for sheet, (r, c) in cells:
            self.cols.setdefault(sheet, {}).setdefault(c, []).append(r)
        for cols in self.cols.values():
            for rows in cols.values():
                rows.sort()

    def rows(self, sheet, c1, c2, lo, hi) -> list:
        """그 범위에 든 행들(열마다 201개까지 — 그보다 많은지만 쓴다)."""
        cols = self.cols.get(sheet)
        if not cols:
            return []
        out = []
        for c in range(c1, c2 + 1) if c2 - c1 < len(cols) else [c for c in cols if c1 <= c <= c2]:
            rows = cols.get(c)
            if rows:
                at = bisect.bisect_left(rows, lo)
                out += rows[at:min(bisect.bisect_right(rows, hi), at + 201)]
        return out


class _Graph:
    """저장이 끝난 통합문서의 수식 사이의 참조 — 이번에 쓴 수식이 든 순환을 찾는다.

    한 번 끝까지 본 칸은 다시 보지 않는다. 누계처럼 긴 범위를 겹쳐 참조해도 칸 수만큼만 돈다(_next 로 건너뛴다)."""

    def __init__(self, saved, written):
        self.saved, self.written = saved, written        # written = {(시트, (행, 열)): 참조 [(시트, 열 · 행 범위)]}
        self._cols: dict = {}
        self._names: dict = {}

    def _rows(self, sheet, c):
        """그 열의 수식 (행들, 다음에 볼 자리들)."""
        cols = self._cols.get(sheet)
        if cols is None:
            cells = set(self.saved.formulas(sheet)) | {p for s, p in self.written if s == sheet}
            cols = self._cols[sheet] = {}
            for r, col in sorted(cells):
                cols.setdefault(col, ([], []))[0].append(r)
            for rows, nxt in cols.values():
                nxt.extend(range(len(rows) + 1))
        return cols if c is None else cols.get(c, ((), ()))

    def _next(self, nxt, k):
        root = k
        while nxt[root] != root:
            root = nxt[root]
        while nxt[k] != root:
            nxt[k], k = root, nxt[k]
        return root

    def done(self, node) -> None:
        sheet, (r, c) = node
        rows, nxt = self._rows(sheet, c)
        k = bisect.bisect_left(rows, r)
        nxt[k] = k + 1

    def areas(self, node) -> list:
        found = self.written.get(node)
        if found is None:
            sheet, at = node
            f = self.saved.formulas(sheet).get(at)
            found = self.resolve(fm.areas(_bare(f), sheet, base=False), at[0]) if f else []
        return found

    def resolve(self, found, row=0, deep=0) -> list:
        """이름과 표를 셀 범위로 푼다. row = 그 수식이 있는 행([#This Row] 는 그 행만 본다)."""
        out = []
        for a in found:
            if isinstance(a[1], int):                     # (시트, 범위) — 시트 이름이 name · table 일 수도 있다
                name = self.saved.sheets.get(a[0].casefold())
                if name is not None:
                    out.append((name, *a[1:]))
            elif a[0] == "name":
                key = a[1].casefold(), a[2]
                if key not in self._names:
                    text = self.saved.name_text(a[1], a[2]) if deep < 8 else None
                    self._names[key] = self.resolve(fm.areas((text, 0, 0), a[2]), deep=deep + 1) if text else []
                out += self._names[key]
            else:
                table = self.saved.table(a[1])
                if table is not None:
                    cols = [c for n in fm.table_columns(a[2]) if (c := table.cols.get(n.casefold()))]
                    first, last = (row, row) if row and fm.this_row(a[2]) else (table.first, table.last)
                    if cols and "]:[" in a[2].replace(" ", ""):
                        cols = range(min(cols), max(cols) + 1)
                    out += [(table.sheet, c, c, first, last) for c in cols]
        return out

    def loops(self, start):
        """start 에서 닿는 순환들을 하나씩 낸다. 부르는 쪽이 고리를 끊으면 그 자리에서 이어 찾는다."""
        path, at, frames = [start], {start: 0}, [[self.areas(start), 0, 0]]
        while frames:
            frame = frames[-1]
            node = self._step(frame)
            if node is None:
                frames.pop()
                self.done(path[-1])
                del at[path.pop()]
            elif node in at:
                k = at[node]
                yield path[k:]
                for n in path[k:]:
                    del at[n]
                del path[k:], frames[k:]
            else:
                at[node] = len(path)
                path.append(node)
                frames.append([self.areas(node), 0, 0])

    def _step(self, frame):
        """그 칸이 참조하는, 아직 끝나지 않은 다음 수식 칸."""
        found = frame[0]
        while frame[1] < len(found):
            sheet, c1, c2, lo, hi = found[frame[1]]
            cols = self._rows(sheet, None)
            wanted = range(c1, c2 + 1) if c2 - c1 < len(cols) else sorted(c for c in cols if c1 <= c <= c2)
            while frame[2] < len(wanted):
                c = wanted[frame[2]]
                rows, nxt = cols.get(c, ((), ()))
                if rows:
                    k = self._next(nxt, bisect.bisect_left(rows, lo))
                    if k < len(rows) and rows[k] <= hi:
                        return sheet, (rows[k], c)
                frame[2] += 1
            frame[1] += 1
            frame[2] = 0
        return None


def _cyclic(saved, written) -> set:
    """이번에 쓴 수식 가운데 순환에 드는 칸들 — 고리마다 이번에 쓴 칸을 모두 뺀다. 원래 있던 순환은 그대로 둔다."""
    graph, out = _Graph(saved, dict(written)), set()
    for start in written:
        while start in graph.written:
            sheet, (r, c) = start
            rows, nxt = graph._rows(sheet, c)
            if nxt[bisect.bisect_left(rows, r)] != bisect.bisect_left(rows, r):
                break                                     # 이미 끝까지 보았다
            for loop in graph.loops(start):
                mine = [n for n in loop if n in graph.written]
                for n in mine:
                    del graph.written[n]                  # 받는 파일에 있던 수식으로 돌아가거나 값이 된다
                    if n[1] not in saved.formulas(n[0]):
                        graph.done(n)
                out.update(mine)
                if not mine:
                    for n in loop:
                        graph.done(n)
    return out


# ── 끝내기 ───────────────────────────────────────────────────────────────────

def finish(path, plans, moved, *, native_scope=None) -> Done:
    """값 저장이 끝난 작업 사본 path 에 수식을 쓴다.

    plans = 이번에 저장한 모든 시트의 FormulaPlan(수식이 없는 시트도 — 다른 시트의 참조를 옮길 때 짝을 쓴다),
    moved = {시트: (지운 행 번호들, [새 행 번호])}(_write_patches_to_file 의 info["moved"])."""
    if not any(p.cells for p in plans):
        return Done()
    merge = _Merge(path, plans, moved)
    texts, refused, sources, stay, risky, todo = {}, {}, {}, set(), set(), {}
    for plan in plans:
        if plan.cells:
            _move_sheet(merge, plan, texts, refused, sources, stay, risky, todo)
    if not merge.saved.iterates:
        graph = _Graph(merge.saved, {})
        written = {}
        for key, text in texts.items():
            if text is not None:
                reads = [b for b in todo[key][1].boxes if not (isinstance(b, fm.Box) and b.base)]
                written[key] = graph.resolve(_areas_of(todo[key][1]._replace(boxes=reads), key[0]), key[1][0])
        for key in _cyclic(merge.saved, written):
            texts[key], refused[key] = None, fm.CYCLE
            risky.discard(key)
            del todo[key]
    risky |= _subtotals(merge, texts, todo)
    return _report(merge, texts, refused, sources, stay, _spread(merge, todo, risky), native_scope)


_SUBTOTAL = re.compile(r"\b(?:SUBTOTAL|AGGREGATE)\(", re.I).search


def _subtotals(merge, texts, todo) -> set:
    """SUBTOTAL · AGGREGATE 는 범위 안의 다른 소계 칸을 빼고 계산한다 — 소계인 칸이 두 파일에서 다르면 결과가 달라질 수 있다."""
    known, out = {}, set()
    for key, (tag, moved) in todo.items():
        if texts[key] is None and key not in merge.saved.formulas(key[0]) or not _SUBTOTAL(
                texts[key] or merge.saved.formulas(key[0])[key[1]][0]):
            continue
        for box in moved.boxes:
            if not isinstance(box, fm.Box):
                continue
            p = box.pair
            if id(p) not in known:
                source = next(n for (t, n), q in merge.pairs.items() if q is p)
                source = merge.worlds[tag].sheets[source]
                now = {**{at: f[0] for at, f in merge.saved.formulas(p.name).items() if (p.name, at) not in texts or (p.name, at) in todo},
                       **{at: t for (s, at), t in texts.items() if s == p.name and t}}
                want = {(p.rows.one(r + 1) if p.rows else r + 1, p.cols.one(c + 1) if p.cols else c + 1)
                        for (r, c), f in merge.worlds[tag].scan(source)[0].items() if _SUBTOTAL(f[0])}
                known[id(p)] = _Flags()
                known[id(p)].add((p.name, at) for at in want ^ {at for at, f in now.items() if _SUBTOTAL(f)} if None not in at)
            if known[id(p)].rows(p.name, *box.dst):
                out.add(key)
    return out


def _areas_of(moved, sheet) -> list:
    return [(b.pair.name, *b.dst) if isinstance(b, fm.Box) else ("name", b[1], b[3]) if b[0] == "name" else b[:3]
            for b in moved.boxes if isinstance(b, fm.Box) or b[0] != "book"]


def _move_sheet(merge, plan, texts, refused, sources, stay, risky, todo) -> None:
    """한 시트의 칸들을 옮긴다. texts = {(시트, 받는 칸): 옮긴 수식 또는 None}, stay = 받는 파일의 수식을 그대로 둘 칸들."""
    saved, sheet = merge.saved, merge.sheet_of(plan)
    now = saved.formulas(sheet)
    fixed = saved.fixed.get(sheet) or frozenset()
    data = loaders._sheet_xml(saved.path, sheet)
    arrays: dict = {}                                     # 행 → 배열 수식이 채우는 열 범위들
    for a, b, c, d in cell_scan.array_ranges(data) if data else ():
        for r in range(a + 1, c + 2):
            arrays.setdefault(r, []).append((b + 1, d + 1))
    deleted, added = merge.moved.get(plan.sheet) or (set(), [])
    gone = sorted(deleted)
    for cell in plan.cells:
        row = added[cell.new] if cell.tgt[0] is None else xw._shift_row_num(cell.tgt[0], gone, deleted)
        if row is None:
            continue
        own, tag = (row, cell.tgt[1]), cell.tag
        key, f = (sheet, own), plan.formulas[tag][0][cell.src[0] - 1, cell.src[1] - 1]
        sources[key] = plan, cell, f
        try:
            if xw._cell_ref(row - 1, own[1] - 1) in fixed or any(
                    b <= own[1] <= d for b, d in arrays.get(row, ())):
                raise fm.Refuse(fm.PLACE)
            if _is_array(f) or not f[0]:
                raise fm.Refuse(fm.KIND)
            if merge.worlds[tag].is_1904 != saved.is_1904:
                raise fm.Refuse(fm.DATE)
            mover = merge.mover(plan, tag)
            before = plan.now.get((cell.tgt[0] - 1, cell.tgt[1] - 1)) if cell.tgt[0] else None
            moved = mover(f, cell.src, own, before if before and not _is_array(before) else None)
            texts[key] = moved.text
        except fm.Refuse as e:
            why = e.args[0]
            texts[key], refused[key] = None, why
            if not (cell.same and own in now and (why in _ALIKE or fm.render(f) == fm.render(now[own]))):
                continue
            stay.add(key)                                 # 두 파일의 수식이 같다 — 받는 파일의 수식을 그대로 둔다
            try:
                moved = merge.mover(plan, tag).stay(_bare(f), cell.src, own, _bare(now[own]))
            except fm.Refuse:
                moved = None
            if moved is None or why not in _ALIKE:        # 견줄 방법이 없거나, 글자는 같아도 가리키는 줄이 다르다
                risky.add(key)
            if moved is None:
                continue
        todo[key] = tag, moved
        if moved.risky or merge.changed(tag, moved):
            risky.add(key)


def _spread(merge, todo, risky) -> set:
    """결과가 달라질 수 있는 수식을 참조하는 수식도 그렇다. 찾은 칸을 바로 더하고 시트 순서와 그 반대로 번갈아 훑는다 —
    잔액처럼 아래로(위로) 이어지는 수식은 한 번에 끝난다."""
    known, names = set(risky), _Graph(merge.saved, {})
    flags = _Flags()
    flags.add(risky)
    order = sorted(todo)
    for _ in range(SPREAD):
        n = len(known)
        for key in order:
            if key in known:
                continue
            moved = todo[key][1]
            for box in moved.boxes:
                if isinstance(box, fm.Box):
                    rows = flags.rows(box.pair.name, *box.dst)
                    if rows and box.pick and moved.keys and len(rows) <= 200:
                        grid = box.pair.grid(1)
                        rows = any(fm.word(v) in moved.keys for r in rows if r <= len(grid) for v in grid[r - 1])
                else:
                    rows = any(flags.rows(*a) for a in names.resolve(_areas_of(moved._replace(boxes=[box]), key[0]), key[1][0]))
                if rows:
                    known.add(key)
                    bisect.insort(flags.cols.setdefault(key[0], {}).setdefault(key[1][1], []), key[1][0])
                    break
        if len(known) == n:
            break
        order.reverse()
    return known


def _report(merge, texts, refused, sources, stay, risky, native_scope) -> Done:
    """수식을 쓰고 결과를 모은다."""
    kept = alone = same = 0
    values, skipped, skipped_cells, differs, blank, todo, closed, loss = [], [], {}, [], [], {}, set(), [0, 0, 0]
    for key in sorted(texts):
        (sheet, own), text = key, texts[key]
        plan, cell, f = sources[key]
        ref = xw._cell_ref(own[0] - 1, own[1] - 1)
        now = merge.saved.formulas(sheet).get(own)
        is_text = bool(plan.formulas[cell.tag][1].get(cell.src[0] - 1, 0) >> cell.src[1] - 1 & 1)
        if text is not None or key in stay:
            as_is = text is None or now is not None and not _is_array(now) and fm.render(now) == text
            if as_is and cell.only:
                same += 1                                 # 값도 수식도 이미 같다
                continue
            kept += 1
            if key in risky:
                differs.append(FormulaNote(sheet, ref, shown(f)))
            if not as_is:
                todo.setdefault(sheet, {})[ref] = text, is_text
                closed.add((sheet, ref))
                alone += cell.only
            continue
        if cell.only and cell.same:
            same += 1
            continue
        note = FormulaNote(sheet, ref, shown(f), refused[key])
        if cell.only:
            skipped.append(note)
            skipped_cells.setdefault(plan.sheet, set()).add(cell.show)
            continue
        values.append(note)
        closed.add((sheet, ref))
        loss[cell.loss] += 1
        if cell.empty:
            todo.setdefault(sheet, {})[ref] = None, False       # 자리만 잡아 둔 칸을 비운다
            if not is_text:
                blank.append((plan.sheet, cell.show, f"{sheet}!{ref}"))
        elif cell.same:
            todo.setdefault(sheet, {})[ref] = "", False         # 남겨 둔 수식을 떼고 값만 남긴다
    manual = bool(todo) and xw._write_formulas(merge.saved.path, todo, native_scope=native_scope)
    result = FormulaResult(kept, tuple(values), tuple(skipped), skipped_cells, tuple(differs), *loss[1:], same)
    log.info("수식 포함 저장: 수식 %d · 값 %d · 건너뜀 %d · 결과가 달라질 수 있음 %d", kept, len(values), len(skipped), len(differs))
    written = len(closed) > len(values)
    return Done(result, blank, closed, written, manual and written, alone, same)
