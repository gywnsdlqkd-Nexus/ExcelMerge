# -*- coding: utf-8 -*-
"""병합이 파일에 남길 결과를 저장 전에 세는 순수 로직 — 2파일 · 3파일이 같이 쓴다(Qt 없음).

· find_new_duplicates : 병합하면 **새로** 겹치는 ID(원래 유일하던 열). 신규 행만 골라 병합하면 다른 번호의
  같은 TextID 가 두 줄이 되는데, 데이터 변환기는 첫 키 열만 봐서 걸러지지 않는다.
· merge_effects       : 수식이 값으로 바뀌는 칸 · 값이 빈칸으로 덮이는 칸.
· misplaced_new_rows  : 화면에서는 사이에 보이지만 저장하면 시트 끝에 붙는 새 행.
· is_read_only        : 쓰기 속성이 꺼진 파일(P4V 체크아웃 전이 대부분).

화면마다 매트릭스 모양이 달라 '어느 자리가 받는 파일인가' 를 Layout 으로 넘긴다.
"""
import os
import stat
from collections import namedtuple

from .constants import DIR_A2B, DIR_B2A

# tgt = (칸 튜플에서 받는 값 자리, 행·열 메타에서 받는 파일 자리)
# srcs = {결정: (칸 튜플에서 주는 값 자리, 메타에서 주는 파일 자리)}
Layout = namedtuple("Layout", "tgt srcs")
Duplicate = namedtuple("Duplicate", "column count examples")   # examples = [(값, 행 이름, 행 이름)]
Effects = namedtuple("Effects", "formulas blanks")             # formulas = None 이면 아직 모름

# 이름이 ID 로 끝나지 않는 열은 표가 작으면 우연히 유일할 수 있다 — 이 행 수부터 본다.
MIN_ROWS = 20
MAX_EXAMPLES = 3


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


def _looks_like_id(name: str) -> bool:
    return name.strip().lower().endswith("id")


def _unique(values) -> bool:
    """빈칸 없이 모두 다른가. 대소문자는 가리지 않는다(키 매칭과 같다)."""
    seen = set()
    for v in values:
        v = (v or "").strip().casefold()
        if not v or v in seen:
            return False
        seen.add(v)
    return bool(seen)


def find_new_duplicates(matrix, row_meta, col_meta, decisions: dict, layout: Layout,
                        key_row: int = 0, key_col: int = 0) -> list:
    """이대로 저장하면 받는 파일에서 **새로** 겹치는 값 → [Duplicate].

    받는 파일과 주는 파일에서 모두 빈칸 없이 유일하던 열만 본다 — 원래 겹치는 열(분류 · 그룹)이나 빈칸이
    있는 열까지 세면 병합마다 묻게 된다. 열 이름이 ID 로 끝나지 않으면 MIN_ROWS 행부터 본다.
    비교에서 이미 빠진 행(키가 비었거나 겹친 행)은 매트릭스에 없어 세지 못한다.
    """
    tv, tm = layout.tgt
    first = key_row + 1
    decided: dict = {}                 # 열 → {행: 결정}
    dead: set = set()                  # 지워질 행
    added: set = set()                 # 새로 붙을 행
    for (r, c), d in decisions.items():
        if r < first or not _writes(r, c, d, row_meta, col_meta, layout):
            continue
        if _is_removal(r, d, row_meta, layout):
            dead.add(r)
            continue
        if _meta(row_meta, r, tm, r) is None:
            added.add(r)
        decided.setdefault(c, {})[r] = d
    if not decided:
        return []
    have = [r for r in range(first, len(matrix)) if _meta(row_meta, r, tm, r) is not None]
    by_src: dict = {}

    def src_rows(mi):
        if mi not in by_src:
            by_src[mi] = [r for r in range(first, len(matrix))
                          if _meta(row_meta, r, mi, r) is not None]
        return by_src[mi]

    def name_of(c):
        cell = matrix[key_row][c] if matrix else ("", "", "")
        return cell[tv] or next((cell[vi] for vi, _m in layout.srcs.values() if cell[vi]), "")

    def key_of(r):
        row = matrix[r]
        d = decided.get(key_col, {}).get(r)
        vi = layout.srcs[d][0] if d is not None else tv
        return (row[key_col][vi] if key_col < len(row) else "") or f"{r + 1}행"

    out = []
    for c in sorted(decided):
        mine = decided[c]
        # 값이 그대로인 칸뿐이면 겹칠 수 없다
        if all(matrix[r][c][layout.srcs[d][0]] == matrix[r][c][tv] for r, d in mine.items()):
            continue
        name = name_of(c)
        if len(have) < MIN_ROWS and not _looks_like_id(name):
            continue
        if not _unique(matrix[r][c][tv] for r in have):
            continue
        if not all(_unique(matrix[r][c][vi] for r in src_rows(mi))
                   for vi, mi in (layout.srcs[d] for d in set(mine.values()))):
            continue
        seen: dict = {}
        count, examples = 0, []
        for r in range(first, len(matrix)):
            if r in dead or (r not in added and _meta(row_meta, r, tm, r) is None):
                continue
            d = mine.get(r)
            v = matrix[r][c][layout.srcs[d][0] if d is not None else tv] or ""
            k = v.strip().casefold()
            if not k:
                continue
            if k in seen:
                count += 1
                if len(examples) < MAX_EXAMPLES:
                    examples.append((v, key_of(seen[k]), key_of(r)))
            else:
                seen[k] = r
        if count:
            out.append(Duplicate(name or f"{c + 1}번째 열", count, examples))
    return out


def merge_effects(matrix, row_meta, col_meta, decisions: dict, layout: Layout,
                  formulas=None) -> Effects:
    """받는 파일에 이미 있는 칸 중 (수식이 값으로 바뀌는 칸, 값이 빈칸으로 덮이는 칸).

    formulas = 받는 파일의 수식 칸 {(파일 행, 파일 열)}, 아직 읽지 못했으면 None(→ Effects.formulas 도 None).
    행 삭제로 사라지는 칸과 값이 같아 쓰지 않는 칸은 세지 않는다.
    """
    tv, tm = layout.tgt
    n_formula, n_blank = 0, 0
    for (r, c), d in decisions.items():
        if not _writes(r, c, d, row_meta, col_meta, layout):
            continue
        fr = _meta(row_meta, r, tm, r)
        if fr is None or _is_removal(r, d, row_meta, layout):
            continue
        old, new = matrix[r][c][tv], matrix[r][c][layout.srcs[d][0]]
        if old == new:
            continue
        if formulas and (fr, _meta(col_meta, c, tm, c)) in formulas:
            n_formula += 1
        if old and not new:
            n_blank += 1
    return Effects(None if formulas is None else n_formula, n_blank)


def misplaced_new_rows(row_meta, decisions: dict, layout: Layout) -> int:
    """받는 파일에 새로 붙는 행 중 화면에서 그 뒤에 원래 있던 행이 보이는 것 — 저장하면 자리가 달라진다."""
    tm = layout.tgt[1]
    if not row_meta:
        return 0
    last = max((r for r in range(len(row_meta)) if row_meta[r][tm] is not None), default=-1)
    return len({r for (r, _c), d in decisions.items()
                if d in layout.srcs and r < last and row_meta[r][tm] is None})


# ── 문구 ─────────────────────────────────────────────────────────────────────

def effects_text(eff: Effects) -> str:
    """'수식 3칸이 값으로 바뀜 · 값이 있던 2칸이 빈칸이 됨'. 알릴 것이 없으면 ''."""
    parts = []
    if eff.formulas:
        parts.append(f"수식 {eff.formulas}칸이 값으로 바뀜")
    if eff.blanks:
        parts.append(f"값이 있던 {eff.blanks}칸이 빈칸이 됨")
    return " · ".join(parts)


def tail_rows_text(n: int) -> str:
    return f"새 행 {n}개는 화면 자리가 아니라 시트 끝에 붙음" if n else ""


def duplicates_text(found) -> str:
    """found = [(시트 이름 또는 None, [Duplicate])] → 질문 본문."""
    lines = []
    for sheet, dups in found:
        where = f"[{sheet}] " if sheet else ""
        for d in dups:
            lines.append(f"{where}{d.column} {d.count}개가 겹칩니다")
            lines += [f"    {v}  —  {a} · {b}" for v, a, b in d.examples]
            if d.count > len(d.examples):
                lines.append("    …")
    return ("병합하면 지금은 하나씩인 값이 두 줄이 됩니다.\n\n" + "\n".join(lines)
            + "\n\n이미 있는 행을 함께 병합하거나 지워야 할 수 있습니다. 그래도 저장할까요?")


# ── 읽기 전용 ────────────────────────────────────────────────────────────────

READ_ONLY_HINT = "읽기 전용 파일입니다 — P4V 에서 체크아웃했는지 확인하세요."


def is_read_only(path: str) -> bool:
    """파일의 쓰기 속성이 꺼져 있나. 파일이 없거나 볼 수 없으면 False(단정하지 않는다)."""
    try:
        return bool(path) and os.path.isfile(path) and not (os.stat(path).st_mode & stat.S_IWRITE)
    except OSError:
        return False


def blocked_reason(path: str) -> str:
    """쓸 수 없는 파일의 이유 한 줄. 읽기 전용만 단정하고 나머지는 가능성으로 쓴다."""
    if is_read_only(path):
        return READ_ONLY_HINT
    return "다른 프로그램(Excel 등)에서 열려 있거나 쓰기 권한이 없을 수 있습니다."
