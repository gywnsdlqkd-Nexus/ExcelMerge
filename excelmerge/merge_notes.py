# -*- coding: utf-8 -*-
"""병합이 파일에 남길 결과를 저장 전에 세는 순수 로직 — 2파일 · 3파일이 같이 쓴다(Qt 없음).

· merge_effects       : 수식이 값으로 바뀌는 칸 · 값이 빈칸이나 오류값으로 덮이는 칸.
· array_effects       : 배열 수식이 채운 칸 중 Excel 이 다시 계산해 병합한 값이 사라지는 칸.
· uncached_cells      : 가져올 칸 중 계산 결과가 저장되지 않은 수식(빈 셀로 저장된다).
· formula_cells       : '수식 포함' 으로 저장할 때 수식째 쓸 칸(예상 — 실제 결과는 저장이 FormulaResult 로 알려 준다).
· misplaced_new_rows  : 화면에서는 사이에 보이지만 저장하면 시트 끝에 붙는 새 행.
· is_read_only        : 쓰기 속성이 꺼진 파일(P4V 체크아웃 전이 대부분).

화면마다 매트릭스 모양이 달라 '어느 자리가 받는 파일인가' 를 Layout 으로 넘긴다.
"""
import bisect
import os
import stat
from collections import Counter, namedtuple

from .colref import get_column_letter
from .constants import DIR_A2B, DIR_B2A, STATUS_SAME, ErrorText

# tgt = (칸 튜플에서 받는 값 자리, 행·열 메타에서 받는 파일 자리)
# srcs = {결정: (칸 튜플에서 주는 값 자리, 메타에서 주는 파일 자리)}
Layout = namedtuple("Layout", "tgt srcs")
# formulas = None 이면 아직 모름
Effects = namedtuple("Effects", "formulas blanks errors", defaults=(0,))
# lost = 병합한 값이 남지 않는 칸 [(파일 행, 파일 열)], heads = 첫 칸만 값으로 바뀐 배열 수식 수, rest = 그 나머지 칸 수
ArrayEffects = namedtuple("ArrayEffects", "lost heads rest", defaults=((), 0, 0))
# '수식 포함' 저장의 결과(formula_merge 가 채운다). FormulaNote = 저장한 파일의 시트 · 좌표, 가져온 수식('=…'), 이유 코드.
# kept    = 수식으로 저장한 칸 수(받는 칸에 같은 수식이 있어 그대로 둔 것 포함)
# values  = 수식을 옮길 수 없어 값으로 저장한 칸 [FormulaNote]
# skipped = 값은 같고 수식만 다른 칸인데 옮길 수 없어 건드리지 않은 칸 [FormulaNote], skipped_cells = {시트: {화면 칸}}
# differs = 수식으로 저장했지만 참조하는 값이 달라 다시 계산하면 결과가 달라질 수 있는 칸 [FormulaNote]
# blanks · errors = values 가운데 받는 파일의 값이 빈 셀 · 오류 값으로 바뀐 칸 수
# same    = 옮긴 수식이 받는 칸의 지금 수식과 같아 쓸 것이 없던 칸 수
FormulaNote = namedtuple("FormulaNote", "sheet cell formula reason", defaults=("",))
FormulaResult = namedtuple("FormulaResult", "kept values skipped skipped_cells differs blanks errors same",
                           defaults=(0, (), (), {}, (), 0, 0, 0))


def layout2(direction: str) -> Layout:
    """2파일 (상태, A값, B값) · (A, B)."""
    if direction == DIR_A2B:
        return Layout((2, 1), {DIR_A2B: (1, 0)})
    return Layout((1, 0), {DIR_B2A: (2, 1)})


def layout3() -> Layout:
    """받는 파일을 가운데에 둔 3파일 (상태, 왼쪽, 가운데, 오른쪽) · (왼쪽, 가운데, 오른쪽)."""
    from .diff3_engine import SRC_LEFT, SRC_RIGHT
    return Layout((2, 1), {SRC_LEFT: (1, 0), SRC_RIGHT: (3, 2)})


def _meta(metas, i, mi, default):
    """행·열 메타에서 그 파일의 번호. 메타가 없으면(위치 기준) 화면 번호 그대로."""
    if not metas:
        return default
    return metas[i][mi] if 0 <= i < len(metas) else None


def _writes(r, c, d, row_meta, col_meta, layout) -> bool:
    """이 결정이 실제로 파일에 쓰이나 — build_side_patches 가 건너뛰는 칸(한쪽 전용 열)은 뺀다."""
    vi_mi = layout.srcs.get(d)
    if vi_mi is None or _meta(col_meta, c, layout.tgt[1], c) is None:
        return False
    return (_meta(col_meta, c, vi_mi[1], c) is not None
            or _meta(row_meta, r, vi_mi[1], r) is None)


def _is_removal(r, d, row_meta, layout) -> bool:
    return (_meta(row_meta, r, layout.tgt[1], r) is not None
            and _meta(row_meta, r, layout.srcs[d][1], r) is None)


def merge_effects(matrix, row_meta, col_meta, decisions: dict, layout: Layout,
                  formulas=None, src_formulas=None, with_formulas: bool = False) -> Effects:
    """(수식이 값으로 바뀌는 칸, 값이 빈칸이 되는 칸, 값이 오류값이 되는 칸).

    받는 파일에 있는 칸은 받는 파일의 수식을, 새로 붙는 행의 칸은 가져오는 파일의 수식을 센다(둘 다 계산 값만
    남는다). 결과가 빈 수식을 새 행에 가져오는 칸은 세지 않는다(쓰는 값이 없다).
    formulas = 받는 파일의 수식 칸 {(파일 행, 파일 열)}, 아직 읽지 못했으면 None(→ Effects.formulas 도 None).
    src_formulas = {결정: 가져오는 파일의 수식 칸}.
    행 삭제로 사라지는 칸과 값이 같아 쓰지 않는 칸은 세지 않는다.
    with_formulas = '수식 포함' 저장 — 가져오는 칸이 수식이면 수식째 들어가므로 세지 않는다(formula_cells 가 센다).
    """
    tv, tm = layout.tgt
    n_formula, n_blank, n_error = 0, 0, 0
    for (r, c), d in decisions.items():
        # 준비를 바꿀 때마다 전체를 다시 센다(7만 칸) — 싼 판정부터 해서 대부분을 먼저 거른다
        src = layout.srcs.get(d)
        fr = _meta(row_meta, r, tm, r)
        if src is None:
            continue
        cell = matrix[r][c]
        old, new = cell[tv], cell[src[0]]
        if with_formulas and _source_at(r, c, d, row_meta, col_meta, layout) in ((src_formulas or {}).get(d) or ()):
            continue
        if fr is None:
            flags = (src_formulas or {}).get(d)
            if (flags and new and _meta(col_meta, c, tm, c) is not None
                    and (_meta(row_meta, r, src[1], r), _meta(col_meta, c, src[1], c)) in flags):
                n_formula += 1
            continue
        if (old == new or not _writes(r, c, d, row_meta, col_meta, layout)
                or _is_removal(r, d, row_meta, layout)):
            continue
        if formulas and (fr, _meta(col_meta, c, tm, c)) in formulas:
            n_formula += 1
        if old and not new:
            n_blank += 1
        elif old and isinstance(new, ErrorText) and not isinstance(old, ErrorText):
            n_error += 1
    return Effects(None if formulas is None else n_formula, n_blank, n_error)


def _source_at(r, c, d, row_meta, col_meta, layout) -> tuple:
    mi = layout.srcs[d][1]
    return _meta(row_meta, r, mi, r), _meta(col_meta, c, mi, c)


def formula_cells(matrix, row_meta, col_meta, decisions: dict, layout: Layout, src_formulas: dict):
    """'수식 포함' 으로 저장하면 수식째 쓸 칸 수. 가져오는 파일의 수식 위치를 아직 모르면(src_formulas[결정] 이 None) None.
    옮길 수 없는 수식은 저장할 때에야 알 수 있어 예상 수다."""
    n = 0
    for (r, c), d in decisions.items():
        if d not in layout.srcs:
            continue
        flags = src_formulas.get(d)
        if flags is None:
            return None
        if (_source_at(r, c, d, row_meta, col_meta, layout) in flags
                and _meta(col_meta, c, layout.tgt[1], c) is not None):
            n += 1
    return n


def unlike_arrays(row_meta, col_meta, decisions: dict, layout: Layout, arrays, src_arrays: dict) -> list:
    """받는 파일의 배열 수식 범위에서, 가져올 파일(src_arrays = {결정: 범위들})의 같은 자리에도 같은 크기로 있는 것을 뺀다 —
    '수식 포함' 이면 수식이 남아 값으로 바뀌지 않는다(두 수식이 다르면 저장한 결과로 알린다)."""
    ti = layout.tgt[1]
    at = {(d, *_source_at(r, c, d, row_meta, col_meta, layout)): (_meta(row_meta, r, ti, r), _meta(col_meta, c, ti, c))
          for (r, c), d in decisions.items() if d in layout.srcs} if arrays else {}
    kept = {(*at[d, a[0], a[1]], a[2] - a[0], a[3] - a[1])
            for d, found in src_arrays.items() for a in found if (d, a[0], a[1]) in at}
    return [a for a in arrays if (a[0], a[1], a[2] - a[0], a[3] - a[1]) not in kept]


def array_effects(matrix, row_meta, col_meta, decisions: dict, layout: Layout, arrays) -> ArrayEffects:
    """배열 수식 범위(arrays = cell_scan.array_ranges, 받는 파일 좌표)에 쓰는 칸이 어떻게 되나.

    수식은 범위의 첫 칸에만 있다. 첫 칸이 남아 있으면 Excel 이 파일을 열 때 나머지 칸을 다시 계산해 병합한 값이
    사라진다(lost). 첫 칸을 값으로 바꾸거나 그 행을 지우면 수식이 없어지므로 쓴 값은 남고, 쓰지 않은 나머지
    칸은 지금 값으로 굳는다(rest). 범위를 모두 바꾸면 알릴 것이 없다."""
    if not arrays:
        return ArrayEffects()
    tv, tm = layout.tgt
    written, dead = set(), set()
    for (r, c), d in decisions.items():
        src = layout.srcs.get(d)
        fr = _meta(row_meta, r, tm, r)
        if src is None or fr is None:
            continue
        if _is_removal(r, d, row_meta, layout):
            dead.add(fr)
        elif matrix[r][c][tv] != matrix[r][c][src[0]] and _writes(r, c, d, row_meta, col_meta, layout):
            written.add((fr, _meta(col_meta, c, tm, c)))
    gone = sorted(dead)
    lost, heads, rest = [], 0, 0
    for r1, c1, r2, c2 in arrays:
        # 배열 수식이 수천 개여도 느려지지 않게 — 범위와 쓴 칸 중 적은 쪽을 돈다
        if (r2 - r1 + 1) * (c2 - c1 + 1) <= len(written):
            hit = [(r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1) if (r, c) in written]
        else:
            hit = [k for k in written if r1 <= k[0] <= r2 and c1 <= k[1] <= c2]
        if (r1, c1) not in written and r1 not in dead:
            lost += hit
            continue
        rows = r2 - r1 + 1 - (bisect.bisect_right(gone, r2) - bisect.bisect_left(gone, r1))
        left = rows * (c2 - c1 + 1) - len(hit)
        if left:
            heads += 1
            rest += left
    return ArrayEffects(tuple(sorted(set(lost))), heads, rest)


def uncached_cells(matrix, row_meta, col_meta, decisions: dict, layout: Layout, uncached: dict) -> list:
    """가져올 칸 중 소스가 **결과 없는 수식**인 것 → [(결정, 소스 행, 소스 열)] (0부터, 화면 순서).

    uncached = {결정: 그 소스 파일의 결과 없는 수식 칸들}. 새로 붙는 행은 준비에 없는 '같음' 칸(양쪽 다 빈
    글자로 보인다)까지 본다 — 저장하면 그 칸이 빈 셀로 남는다. 값이 같아 쓰지 않는 칸은 뺀다."""
    if not any(uncached.values()):
        return []
    tv, tm = layout.tgt
    todo = {k: d for k, d in decisions.items() if d in layout.srcs}
    new_rows: dict = {}                      # 새 행 → 가장 왼쪽 결정(준비에 없는 칸의 출처)
    for (r, c), d in todo.items():
        if _meta(row_meta, r, tm, r) is None and (r not in new_rows or c < new_rows[r][0]):
            new_rows[r] = (c, d)
    for r, (_c, d) in new_rows.items():
        for c, cell in enumerate(matrix[r]):
            if cell[0] == STATUS_SAME:
                todo.setdefault((r, c), d)
    out = []
    for (r, c), d in sorted(todo.items()):
        vi, mi = layout.srcs[d]
        cell = matrix[r][c]
        at = (_meta(row_meta, r, mi, r), _meta(col_meta, c, mi, c))
        if (at in uncached.get(d, ()) and _meta(col_meta, c, tm, c) is not None
                and (r in new_rows or cell[tv] != cell[vi])):
            out.append((d, *at))
    return out


def misplaced_new_rows(row_meta, decisions: dict, layout: Layout) -> int:
    """받는 파일에 새로 붙는 행 중 화면에서 그 뒤에 원래 있던 행이 보이는 것 — 저장하면 자리가 달라진다.
    뒤에 보이던 행이 이번에 모두 지워지면 새 행은 보이는 자리(끝)에 그대로 있다."""
    tm = layout.tgt[1]
    if not row_meta:
        return 0
    mine = {(r, d) for (r, _c), d in decisions.items() if d in layout.srcs}
    dead = {r for r, d in mine if _is_removal(r, d, row_meta, layout)}
    last = next((r for r in range(len(row_meta) - 1, -1, -1)
                 if row_meta[r][tm] is not None and r not in dead), -1)
    return len({r for r, _d in mine if r < last and row_meta[r][tm] is None})


# ── 문구 ─────────────────────────────────────────────────────────────────────

def effects_text(eff: Effects) -> str:
    """'값으로 대체: 수식 3개 · 빈 셀로 대체: 셀 2개 · 오류 값으로 대체: 셀 1개'. 알릴 것이 없으면 ''."""
    parts = []
    if eff.formulas:
        parts.append(f"값으로 대체: 수식 {eff.formulas}개")
    if eff.blanks:
        parts.append(f"빈 셀로 대체: 셀 {eff.blanks}개")
    if eff.errors:
        parts.append(f"오류 값으로 대체: 셀 {eff.errors}개")
    return " · ".join(parts)


def formulas_text(n) -> str:
    """'수식 포함: 수식 3개' — 수식째 저장할 칸(formula_cells). 없거나 아직 모르면 ''."""
    return f"수식 포함: 수식 {n:,}개" if n else ""


# 수식을 옮기지 못한 이유 — formula_merge 가 쓰는 코드
FORMULA_REASONS = {
    "row": "참조하는 행이 없음",
    "col": "참조하는 열이 없음",
    "range": "참조 범위가 나뉨",
    "sheet": "참조하는 시트가 없음",
    "other": "참조하는 시트의 행 또는 열 구성이 다름",
    "name": "참조하는 이름이 없음",
    "function": "사용자 정의 함수",
    "table": "참조하는 표가 없음",
    "book": "연결되지 않은 외부 파일",
    "kind": "배열 수식 등 지원하지 않는 형식",
    "place": "수식을 저장할 수 없는 위치",
    "cycle": "순환 참조",
    "date": "날짜 체계가 다름",
    "limit": "수식 길이 또는 시트 범위 초과",
    "pair": "행 또는 열의 연결이 불확실한 시트",
}


def _reasons(notes) -> str:
    count = Counter(FORMULA_REASONS.get(n.reason, "기타") for n in notes)
    return " · ".join(f"{text} {n:,}개" for text, n in count.most_common())


def _formula_examples(notes, limit: int = 3) -> str:
    cells = [f"{n.sheet}!{n.cell}" if n.sheet else n.cell for n in notes[:limit]]
    return ", ".join(cells) + (f" 외 {len(notes) - limit:,}개" if len(notes) > limit else "")


def formula_result_text(result) -> str:
    """저장 완료 창에 적는 '수식 포함' 저장의 결과. 알릴 것이 없으면 ''. result = FormulaResult 또는 None."""
    if result is None:
        return ""
    parts = []
    if result.kept:
        parts.append(f"수식으로 저장: 셀 {result.kept:,}개")
    lost = effects_text(Effects(0, result.blanks, result.errors))
    for title, notes, more in (("값으로 저장된 수식", result.values, lost), ("병합하지 않은 수식", result.skipped, "")):
        if notes:
            parts.append(f"{title}: 셀 {len(notes):,}개 ({_reasons(notes)}){more and ' · ' + more}\n  {_formula_examples(notes)}")
    if result.same:
        parts.append(f"저장할 파일의 수식과 같아 저장하지 않음: 셀 {result.same:,}개")
    if result.differs:
        parts.append("참조하는 값이나 위치가 달라 Excel에서 다시 계산하면 결과가 달라질 수 있는 수식: "
                     f"셀 {len(result.differs):,}개\n  {_formula_examples(result.differs)}")
    return "\n".join(parts)


def array_text(eff: ArrayEffects) -> str:
    """'Excel 에서 다시 계산됨: 배열 수식의 결과 셀 2개 · 값으로 대체: 배열 수식의 나머지 셀 3개'. 없으면 ''."""
    parts = []
    if eff.lost:
        parts.append(f"Excel에서 다시 계산됨: 배열 수식의 결과 셀 {len(eff.lost)}개")
    if eff.rest:
        parts.append(f"값으로 대체: 배열 수식의 나머지 셀 {eff.rest}개")
    return " · ".join(parts)


def uncached_note(counts) -> str:
    """비교 상태바에 붙일 안내 — counts = [(파일 이름, 결과 없는 수식 수)]. 없으면 ''."""
    parts = [f"{name} {n:,}개" for name, n in counts if n]
    if not parts:
        return ""
    return (f"  | ⚠ 계산 결과가 없는 수식: {', '.join(parts)}(빈 셀로 표시됨)"
            "  | 수식 결과를 비교하려면 Excel에서 파일을 열어 저장하세요.")


def order_notes(*notes) -> str:
    """상태바에 이어 붙일 '  | …' 안내들 — ⚠ 가 붙은 것을 앞에 둔다. 창이 좁으면 뒤쪽이 잘린다."""
    parts = [p for n in notes for p in n.split("  | ") if p]
    parts.sort(key=lambda p: not p.startswith("⚠"))
    return "".join(f"  | {p}" for p in parts)


def auto_header_note(row: int) -> str:
    """제목 줄 아래에서 저절로 찾은 머리글 행(0부터) — 상태바에 덧붙일 말."""
    return f"  | 머리글: {row + 1}행(자동)"


def cell_name(sheet, row: int, col: int) -> str:
    """'Sheet1!C4' — 0부터 센 행 · 열. 시트 이름을 모르면 좌표만."""
    ref = f"{get_column_letter(col + 1)}{row + 1}"
    return f"{sheet}!{ref}" if sheet else ref


def tail_rows_text(n: int) -> str:
    return f"시트 끝에 추가: 행 {n}개" if n else ""


# ── 읽기 전용 ────────────────────────────────────────────────────────────────

READ_ONLY_HINT = "읽기 전용 파일입니다. 파일 속성 또는 버전 관리 도구의 체크아웃 상태를 확인하세요."


def is_read_only(path: str) -> bool:
    """파일의 쓰기 속성이 꺼져 있나. 파일이 없거나 볼 수 없으면 False(단정하지 않는다).
    창이 다시 활성화될 때마다 부른다 — 느린 네트워크 경로를 생각해 파일 상태는 한 번만 묻는다."""
    if not path:
        return False
    try:
        mode = os.stat(path).st_mode
    except (OSError, ValueError):
        return False
    return stat.S_ISREG(mode) and not mode & stat.S_IWRITE


def blocked_reason(path: str) -> str:
    """쓸 수 없는 파일의 이유 한 줄. 읽기 전용만 단정하고 나머지는 가능성으로 쓴다."""
    if is_read_only(path):
        return READ_ONLY_HINT
    return "다른 프로그램에서 사용 중이거나 쓰기 권한이 없을 수 있습니다. 파일을 닫거나 권한을 확인한 후 다시 시도하세요."
