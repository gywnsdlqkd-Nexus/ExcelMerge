# -*- coding: utf-8 -*-
"""'수식 포함' 저장 시험의 도구 — 작은 계산기, 표를 xlsx 로 쓰고 읽기, 무작위 두 표. 합성 데이터만 쓴다.

표는 행 목록이고 칸은 값이나 '=수식' 글자다. Excel 없이 저장한 파일의 수식을 다시 계산해 병합한 값과 견준다."""
import functools
import operator
import random
import re
import shutil
import zipfile
from xml.sax.saxutils import escape

from excelmerge import cell_scan, formula_move as fm, loaders, value_notes
from excelmerge.colref import get_column_letter as letters
from excelmerge.constants import DIR_A2B, STATUS_SAME
from excelmerge.diff_engine import compute_diff, usable_col_meta
from excelmerge.header_row import auto_key
from excelmerge.merge_build import deleted_rows, expand_whole_rows
from excelmerge.workers import StagedMergeWorker


# ── 계산기 ───────────────────────────────────────────────────────────────────

class Err(Exception):
    """수식의 오류 결과(#N/A 등)."""


class Ref:
    def __init__(self, grid, r1, c1, r2, c2):
        self.grid, self.box = grid, (r1, c1, r2, c2)

    def rows(self):
        r1, c1, r2, c2 = self.box
        return [[self.grid(r, c) for c in range(c1, c2 + 1)] for r in range(r1, min(r2, self.grid.n + 1) + 1)]

    def flat(self):
        return [v for row in self.rows() for v in row]

    def value(self):
        v = self.grid(*self.box[:2])
        return 0 if v == "" else v


def _val(x):
    return x.value() if isinstance(x, Ref) else x


def _nums(args):
    for x in args:
        if isinstance(x, Ref):
            yield from (v for v in x.flat() if isinstance(v, (int, float)))
        else:
            yield x


def _vlookup(x, table, k, _exact=1):
    x = _val(x)
    for row in table.rows():
        if row[0] == x:
            return row[k - 1]
    raise Err("#N/A")


def _match(x, table, _exact=1):
    x = _val(x)
    for i, v in enumerate(table.flat(), 1):
        if v == x:
            return i
    raise Err("#N/A")


def _index(table, r, c=1):
    r1, c1 = table.box[:2]
    r, c = r1 + int(_val(r)) - 1, c1 + int(_val(c)) - 1
    return Ref(table.grid, r, c, r, c)


def _offset(table, dr, dc):
    r1, c1 = table.box[:2]
    return Ref(table.grid, r1 + dr, c1 + dc, r1 + dr, c1 + dc)


def _sumproduct(a, b):
    a, b = a.flat(), b.flat()
    if len(a) != len(b):
        raise Err("#VALUE!")
    return sum(x * y for x, y in zip(a, b) if "" not in (x, y))


FUNCTIONS = dict(SUM=lambda *a: sum(_nums(a)), VLOOKUP=_vlookup, MATCH=_match, INDEX=_index, OFFSET=_offset,
                 SUMPRODUCT=_sumproduct)


class _One(Ref):
    """셀 하나 — 값처럼 셈한다."""


for _name in ("add", "sub", "mul", "truediv"):
    _op = getattr(operator, _name)
    setattr(_One, f"__{_name}__", lambda a, b, op=_op: op(a.value(), _val(b)))
    setattr(_One, f"__r{_name}__", lambda a, b, op=_op: op(_val(b), a.value()))


@functools.lru_cache(maxsize=None)
def _compiled(formula):
    out = []
    for tok in fm.scan(formula):
        if tok.kind == "ref":
            c1, c2, r1, r2 = fm._area(tok.ends)
            out.append(f"_One({r1},{c1})" if len(tok.ends) == 1 else f"_Box({r1},{c1},{r2},{c2})")
        elif tok.kind == "func":
            out.append(tok.text + "(")
        else:
            out.append({"open": "(", "close": ")"}.get(tok.kind, tok.text))
    return compile("".join(out), formula, "eval")


class Grid:
    """표 → grid(행, 열) 이 계산한 값(1부터)."""

    def __init__(self, raw):
        self.raw, self.n, self.memo = raw, len(raw), {}

    def __call__(self, r, c):
        if r < 1 or c < 1:
            raise Err("#REF!")
        x = self.raw[r - 1][c - 1] if r <= self.n and c <= len(self.raw[r - 1]) else ""
        if not is_formula(x):
            return "" if x is None else x
        if (r, c) not in self.memo:
            self.memo[r, c] = Err("순환")
            try:
                self.memo[r, c] = self.calc(x, r)
            except Err as e:
                self.memo[r, c] = e
        got = self.memo[r, c]
        if isinstance(got, Err):
            raise got
        return got

    def calc(self, formula, row):
        if "#REF!" in formula:
            raise Err("#REF!")
        env = dict(FUNCTIONS, ROW=lambda: row, _One=lambda r, c: _One(self, r, c, r, c), _Box=lambda *a: Ref(self, *a))
        return _val(eval(_compiled(formula[1:]), {"__builtins__": {}}, env))

    def show(self, r, c, one_step=None) -> str:
        """보이는 글자. one_step = 그 수식만 새로 셈하고 참조한 칸은 이 표의 값을 쓴다."""
        try:
            return text(self(r, c) if one_step is None else self.calc(one_step, r))
        except Err as e:
            return str(e)
        except (TypeError, IndexError):
            return "#VALUE!"

    def values(self) -> list:
        return [[self.show(r, c) for c in range(1, len(row) + 1)] for r, row in enumerate(self.raw, 1)]


def is_formula(x) -> bool:
    return isinstance(x, str) and x[:1] == "="


def text(v) -> str:
    return "" if v in ("", None) else str(int(v)) if isinstance(v, float) and v == int(v) else str(v)


def number(v):
    try:
        f = float(v)
    except ValueError:
        return v
    return int(f) if f == int(f) else f


# ── xlsx ─────────────────────────────────────────────────────────────────────

_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_DOC = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_PKG = "http://schemas.openxmlformats.org/package/2006"
_CT = "application/vnd.openxmlformats-officedocument.spreadsheetml."


def cell_xml(ref, x, shown) -> str:
    f = f"<f>{escape(x[1:])}</f>" if is_formula(x) else ""
    if isinstance(number(shown), (int, float)):
        return f'<c r="{ref}">{f}<v>{shown}</v></c>'
    if f:
        return f'<c r="{ref}" t="{"e" if shown[:1] == "#" else "str"}">{f}<v>{escape(shown)}</v></c>'
    return f'<c r="{ref}" t="inlineStr"><is><t>{escape(shown)}</t></is></c>'


def write_book(path, sheets: dict, *, names=(), calc="", shown=None, edit=None) -> str:
    """{시트 이름: 표} 를 계산한 값과 함께 쓴다. shown = {시트: 보이는 값들}(다른 시트를 참조해 계산기로 셈할 수 없을 때),
    names = [(이름, 가리키는 것)], calc = calcPr 의 속성, edit(시트 이름, xml) → xml."""
    n = range(1, len(sheets) + 1)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", f'{_HEAD}<Types xmlns="{_PKG}/content-types">'
                   '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                   f'<Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="{_CT}sheet.main+xml"/>'
                   + "".join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="{_CT}worksheet+xml"/>' for i in n) + "</Types>")
        z.writestr("_rels/.rels", f'{_HEAD}<Relationships xmlns="{_PKG}/relationships"><Relationship Id="rId1" '
                   f'Type="{_DOC}/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        defined = "".join(f'<definedName name="{k}">{escape(v)}</definedName>' for k, v in names)
        z.writestr("xl/workbook.xml", f'{_HEAD}<workbook xmlns="{_MAIN}" xmlns:r="{_DOC}"><sheets>'
                   + "".join(f'<sheet name="{escape(s)}" sheetId="{i}" r:id="rId{i}"/>' for i, s in zip(n, sheets)) + "</sheets>"
                   + (f"<definedNames>{defined}</definedNames>" if defined else "") + (f"<calcPr {calc}/>" if calc else "") + "</workbook>")
        z.writestr("xl/_rels/workbook.xml.rels", f'{_HEAD}<Relationships xmlns="{_PKG}/relationships">'
                   + "".join(f'<Relationship Id="rId{i}" Type="{_DOC}/worksheet" Target="worksheets/sheet{i}.xml"/>' for i in n)
                   + "</Relationships>")
        for i, (name, raw) in zip(n, sheets.items()):
            vals = (shown or {}).get(name) or Grid(raw).values()
            rows = [(r, "".join(cell_xml(f"{letters(c)}{r}", x, vals[r - 1][c - 1])
                                for c, x in enumerate(row, 1) if x not in ("", None))) for r, row in enumerate(raw, 1)]
            xml = (f'{_HEAD}<worksheet xmlns="{_MAIN}" xmlns:r="{_DOC}"><sheetData>'
                   + "".join(f'<row r="{r}">{cells}</row>' for r, cells in rows if cells) + "</sheetData></worksheet>")
            z.writestr(f"xl/worksheets/sheet{i}.xml", edit(name, xml) if edit else xml)
    return str(path)


def values(path, sheet) -> list:
    return loaders.load_values_any(path, sheet_name=sheet)


def formulas(path, sheet="S") -> dict:
    """{'B3': '=…'} — 공유 수식은 풀어서 적는다."""
    found = cell_scan.formulas_and_texts(loaders._sheet_xml(path, sheet))[0]
    return {f"{letters(c + 1)}{r + 1}": "=" + cell_scan.formula_text((r, c), f) for (r, c), f in found.items()}


def at(ref) -> tuple:
    (_a, c, _b, r), = fm._ends(ref)
    return r, c


# ── 병합 ─────────────────────────────────────────────────────────────────────

class Merged:
    """A → B 로 병합해 저장한 결과."""

    def __init__(self, path, worker, matrix, row_meta, col_meta, cells):
        self.path, self.worker, self.result = path, worker, worker.formulas
        self.matrix, self.row_meta, self.col_meta, self.cells = matrix, row_meta, col_meta, cells

    def formulas(self, sheet="S") -> dict:
        return formulas(self.path, sheet)

    def places(self, sheet="S") -> set:
        """병합한 칸들이 저장한 파일에서 놓인 자리(행, 열) — 새 행은 시트 끝에 붙는다."""
        cells = expand_whole_rows(DIR_A2B, self.matrix, self.row_meta, self.cells, self.col_meta)
        gone = set(deleted_rows(DIR_A2B, self.matrix, self.row_meta, cells).values())
        new = sorted({r for r, _c in cells if self.row_meta[r][1] is None})
        first = len(values(self.path, sheet)) - len(new) + 1
        out = set()
        for r, c in cells:
            row, (src, col) = self.row_meta[r][1], self.col_meta[c] if self.col_meta else (c, c)
            if None not in (src, col) and (row is None or row + 1 not in gone):     # 한쪽에만 있는 열은 쓰지 않는다
                out.add((first + new.index(r) if row is None else row + 1 - sum(g <= row for g in gone), col + 1))
        return out

    def reasons(self) -> dict:
        return {n.cell: n.reason for n in (*self.result.values, *self.result.skipped)}


def compared(a, b, sheet="S", key=None, head=None):
    va, vb = values(a, sheet), values(b, sheet)
    auto = auto_key(va, vb)
    key, head = auto[1] if key is None else key, auto[0] if head is None else head
    cols = usable_col_meta(auto[2], key)
    matrix, row_meta = compute_diff(va, vb, key, head, cols)
    return matrix, row_meta, cols, -1 if key == -1 else head


def pick(a, b, sheet, matrix, row_meta, col_meta, *, insert=True, delete=True, cols=None, same_values=False) -> set:
    """병합할 화면 칸들. same_values = 값은 같고 수식만 다른 칸도 고른다(화면과 같은 판정, 가져오는 칸이 수식일 때만)."""
    out = {(r, c) for r, row in enumerate(matrix) for c, cell in enumerate(row)
           if cell[0] != STATUS_SAME and (insert or row_meta[r][1] is not None) and (delete or row_meta[r][0] is not None)
           and (cols is None or c in cols)}
    if same_values:
        found = value_notes.compare_cells((a, b), sheet, (), matrix, row_meta, col_meta)
        out |= {(r, c) for (r, c), note in found.items() if note.values[0] and (cols is None or c in cols)}
    return out


def merge(a, b, out, sheet="S", *, key=None, head=None, cells=None, jobs=(), with_formulas=True, allow=True, **choice):
    """a(파일) 의 변경을 b 의 사본 out 에 병합 → Merged. jobs = 함께 저장할 다른 시트들, cells(비교 결과) → 병합할 칸."""
    if out != b:
        shutil.copyfile(b, out)
    parts = {}
    for name in (sheet, *jobs):
        matrix, row_meta, cols, top = compared(a, b, name, key, head)
        chosen = cells if cells is not None and name == sheet else pick(a, b, name, matrix, row_meta, cols, **choice)
        parts[name] = matrix, row_meta, dict.fromkeys(chosen, DIR_A2B), cols, top
    matrix, row_meta, staged, cols, _top = parts[sheet]
    extra = [(m, rm, st, name, cm) for name, (m, rm, st, cm, _t) in parts.items() if name != sheet]
    worker = StagedMergeWorker("", out, matrix, row_meta, staged, sheet, a, sheet, cols, extra, allow_ref_breaks=allow,
                               **({"with_formulas": {n: p[4] for n, p in parts.items()}} if with_formulas else {}))
    worker.asked, errors = [], []
    worker.ref_breaks.connect(worker.asked.append)
    worker.error.connect(errors.append)
    worker.run()
    assert not errors, str(errors[0])
    return Merged(out, worker, matrix, row_meta, cols, set(staged))


# ── 무작위 두 표 ─────────────────────────────────────────────────────────────

def _table(records, opt) -> list:
    """records = [(번호, 종류, 값) | None(빈 행) | ('소계', n)]. 같은 opt 로 두 표를 만들면 수식의 모양이 같다."""
    out = [[f"제목{i}"] for i in range(opt["title"])]
    head = len(out) + 1
    first, last = head + 1, head + len(records)
    v = 3 + opt["extra"]
    V, X = letters(v), {n: letters(v + 1 + i) for i, n in enumerate(opt["cols"])}
    side = v + len(opt["cols"]) + 2                       # 옆 조회표
    K, P = letters(side), letters(side + 1)
    out.append(["ID", "K"] + ["NEW"] * opt["extra"] + ["V"] + opt["cols"] + (["", "K2", "P"] if opt["side"] else []))
    start = first
    for r, rec in enumerate(records, first):
        if rec is None:
            out.append([])
        elif rec[0] == "소계":
            out.append(["", f"소계{rec[1]}"] + ["n"] * opt["extra"] + [f"=SUM({V}{start}:{V}{r - 1})"])
            start = r + 1
        else:
            made = {"누계": f"=SUM(${V}${first}:{V}{r})", "앞합": f"=SUM(${V}${head}:{V}{r - 1})", "두배": f"={V}{r}*2",
                    "잔액": f"={X.get('잔액')}{r - 1}+{V}{r}" if r > first else f"={V}{r}", "번호": f"=ROW()-{head}",
                    "찾기": f"=INDEX(${V}${first}:${V}${last},MATCH(B{r},$B${first}:$B${last},0))",
                    "셋째": f"=INDEX(${V}${first}:${V}${last},3)", "이전": f"=OFFSET({V}{r},-1,0)",
                    "비중": f"={V}{r}+${V}${last + 1}", "조회": f"=VLOOKUP(B{r},${K}${first}:${P}${first + 2},2,0)",
                    "곱": f"=SUMPRODUCT({V}{first}:{V}{last - 1},{V}{first + 1}:{V}{last})"}
            out.append([rec[0], rec[1]] + ["n"] * opt["extra"] + [rec[2]] + [made[n] for n in opt["cols"]])
    if opt["total"]:
        out.append(["합계", ""] + [""] * opt["extra"] + [f"=SUM({V}{first}:{V}{last})"])
    if opt["top"]:
        out[0] = ["제목0", f"=SUM({V}{first}:{V}{last + opt['slack']})"]
    if opt["side"]:
        for i, (k, p) in enumerate((("x", 1), ("y", 2), ("z", 3)), first - 1):
            while len(out) <= i:
                out.append([])
            out[i] += [""] * (side + 1 - len(out[i]))
            out[i][side - 1:side + 1] = k, p
    return out


def random_pair(seed) -> tuple:
    """(A 표, B 표, merge 에 넘길 선택) — 행 추가 · 삭제 · 값 변경 · 자리 바꿈 · 정렬 · 열 추가가 섞인다."""
    rnd = random.Random(seed)
    cols = rnd.sample(["누계", "잔액", "두배", "찾기", "번호", "이전", "비중", "앞합", "셋째", "곱"], rnd.randint(1, 4))
    opt = dict(cols=cols, title=rnd.choice([0, 1, 2]), side=rnd.random() < .4, total=rnd.random() < .7,
               slack=rnd.choice([0, 0, 500]), extra=0)
    if opt["side"]:
        cols.append("조회")
    if "비중" in cols and not opt["total"]:
        cols.remove("비중")
    opt["top"] = opt["title"] > 0 and rnd.random() < .5
    a = [(i, rnd.choice("xyz"), rnd.randint(1, 99)) for i in range(1, rnd.randint(3, 9) + 1)]
    if rnd.random() < .3:
        a.insert(rnd.randint(1, len(a)), ("소계", 1))
        a.append(("소계", 2))
    if rnd.random() < .3:
        a.insert(rnd.randint(1, len(a)), None)
    if rnd.random() < .15:                                # 겹치는 키
        a = [(rnd.choice([1, 2, x[0]]), *x[1:]) if x and x[0] != "소계" else x for x in a]
    b = list(a)
    for _ in range(rnd.randint(1, 4)):
        what, rows = rnd.random(), [i for i, x in enumerate(b) if x and x[0] != "소계"]
        i = rnd.choice(rows)
        if what < .35:
            b.insert(rnd.randint(0, len(b)), (100 + rnd.randint(0, 9999), rnd.choice("xyz"), rnd.randint(1, 99)))
        elif what < .6 and len(rows) > 2:
            b.pop(i)
        elif what < .8:
            b[i] = (*b[i][:2], rnd.randint(1, 99))
        elif what < .9:
            j = rnd.choice(rows)
            b[i], b[j] = b[j], b[i]
        else:
            b.sort(key=lambda x: -x[0] if x and x[0] != "소계" else 0)
    choice = dict(key=-1 if rnd.random() < .1 else 0, head=opt["title"])
    mode = rnd.choice(["all", "all", "part", "cols"])
    if mode != "all":
        choice.update(insert=rnd.random() < .5, delete=rnd.random() < .5, same_values=rnd.random() < .5)
    if mode == "cols":
        choice["cols"] = set(rnd.sample(range(12), 5))
    return _table(a, opt), _table(b, dict(opt, extra=int(rnd.random() < .3))), choice
