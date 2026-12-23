# -*- coding: utf-8 -*-
"""병합이 파일에 남길 결과를 저장 전에 세는 순수 로직 — 2파일 · 3파일이 같이 쓴다(Qt 없음).

· merge_effects       : 수식이 값으로 바뀌는 칸 · 값이 빈칸이나 오류값으로 덮이는 칸.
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
Effects = namedtuple("Effects", "formulas blanks")             # formulas = None 이면 아직 모름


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
                  formulas=None) -> Effects:
    """받는 파일에 이미 있는 칸 중 (수식이 값으로 바뀌는 칸, 값이 빈칸이나 오류값으로 덮이는 칸).

    로더가 오류값(#N/A 등)을 빈 글자로 읽어 여기서는 빈칸과 구분되지 않는다(저장은 오류값을 그대로 옮긴다).
    formulas = 받는 파일의 수식 칸 {(파일 행, 파일 열)}, 아직 읽지 못했으면 None(→ Effects.formulas 도 None).
    행 삭제로 사라지는 칸과 값이 같아 쓰지 않는 칸은 세지 않는다.
    """
    tv, tm = layout.tgt
    n_formula, n_blank = 0, 0
    for (r, c), d in decisions.items():
        # 준비를 바꿀 때마다 전체를 다시 센다(7만 칸) — 싼 판정부터 해서 대부분을 먼저 거른다
        src = layout.srcs.get(d)
        fr = _meta(row_meta, r, tm, r)
        if src is None or fr is None:
            continue
        cell = matrix[r][c]
        old, new = cell[tv], cell[src[0]]
        if (old == new or not _writes(r, c, d, row_meta, col_meta, layout)
                or _is_removal(r, d, row_meta, layout)):
            continue
        if formulas and (fr, _meta(col_meta, c, tm, c)) in formulas:
            n_formula += 1
        if old and not new:
            n_blank += 1
    return Effects(None if formulas is None else n_formula, n_blank)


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
    """'수식 3칸이 값으로 바뀜 · 값이 있던 2칸이 빈칸이나 오류 값(#N/A 등)이 됨'. 알릴 것이 없으면 ''."""
    parts = []
    if eff.formulas:
        parts.append(f"값으로 대체되는 수식 {eff.formulas}개")
    if eff.blanks:
        parts.append(f"빈 셀 또는 오류 값으로 대체되는 셀 {eff.blanks}개")
    return " · ".join(parts)


def tail_rows_text(n: int) -> str:
    return f"시트 끝에 추가되는 행 {n}개" if n else ""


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
