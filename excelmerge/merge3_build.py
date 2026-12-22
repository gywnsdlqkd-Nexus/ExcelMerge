"""3파일 병합 패치 구성 — 결정 {(r, c): SRC_LEFT|SRC_RIGHT} 에서 가운데(기준)에 쓸 패치를 만든다.

Qt·파일 접근이 없는 순수 로직이다. 쓸 자리 계산은 2파일의 build_side_patches 를 **그대로**
쓴다 — 3파일 매트릭스를 (왼쪽, 가운데) 또는 (오른쪽, 가운데) 2파일 모양으로 비춰서 넘긴다.
행 삭제(빈 행 승격)·새 행 삽입·한쪽에만 있는 열 규칙이 2파일과 똑같이 적용되고, 거기서 이미
검증된 규칙을 두 번 구현하지 않는다.

서식 좌표는 (태그, 좌표) 로 돌려준다 — 태그는 SRC_LEFT/SRC_RIGHT. 저장 엔진은 소스를
{태그: (경로, 시트)} 로 받아 각 칸의 서식을 제 출처 파일에서 가져온다.
"""
from collections import namedtuple

from .constants import DIR_A2B
from .diff3_engine import S3_CONFLICT, S3_SAME, SRC_LEFT, SRC_RIGHT
from .merge_build import build_side_patches, deleted_rows, new_row_blanks

_SIDE_IDX = {SRC_LEFT: 0, SRC_RIGHT: 2}


class _RowsAs2:
    """3파일 매트릭스를 (소스, 가운데) 2파일 셀로 보이게 — 필요한 행만 그때그때 만든다.
    20만 셀짜리 시트에서 결정이 몇 칸뿐이면 몇 행만 만든다."""

    def __init__(self, matrix, vi):
        self._m = matrix
        self._vi = vi

    def __len__(self):
        return len(self._m)

    def __getitem__(self, r):
        vi = self._vi
        return [(cell[0], cell[vi], cell[2]) for cell in self._m[r]]


class _MetaAs2:
    def __init__(self, meta, i):
        self._m = meta
        self._i = i

    def __len__(self):
        return len(self._m)

    def __getitem__(self, r):
        m = self._m[r]
        return (m[self._i], m[1])


def build_merge3_patches(matrix: list, row_meta3: list, col_meta3: list | None,
                         decisions: dict):
    """반환: (patches, insert_rows, style_src)
      patches     : {cell_ref: value}                         가운데의 기존 셀 덮어쓰기
      insert_rows : {display_r: [(col, value, (tag, ref)|None)]}  가운데에 없는 행(화면 순서)
      style_src   : {target_ref: (tag, source_ref)}
    """
    patches: dict = {}
    inserts: dict = {}
    style_src: dict = {}
    new_src = _new_row_sources(matrix, row_meta3, decisions)
    for src, i in _SIDE_IDX.items():
        # 가져올 값이 가운데 값과 같은 칸은 **쓰지 않는다** — 결과가 같으니 쓸 이유가 없고, 쓰면
        # 그 칸의 수식이 계산값 상수로 바뀐다(행 단위 충돌에서 남긴 쪽 행을 통째로 고를 때
        # 아무도 안 바꾼 수식 칸이 상수가 됐다 — 검토 실측). 비교도 값 기준이라 결과 값은 같다.
        vi = i + 1
        # 새 행은 예외 — 빈 글자로 읽힌 칸이 오류값(#N/A 등)일 수 있어 행의 칸을 모두 넘긴다(new_row_blanks).
        staged = {k: DIR_A2B for k, v in decisions.items()
                  if v == src and (matrix[k[0]][k[1]][vi] != matrix[k[0]][k[1]][2]
                                   or k[0] in new_src)}
        rows, meta = _RowsAs2(matrix, vi), _MetaAs2(row_meta3, i)
        mine = {(r, 0) for r, s in new_src.items() if s == src}
        staged.update(dict.fromkeys(new_row_blanks(DIR_A2B, rows, meta, mine), DIR_A2B))
        if not staged:
            continue
        cm2 = [(t[i], t[1]) for t in col_meta3] if col_meta3 else None
        p, ins, ss = build_side_patches(DIR_A2B, rows, meta, staged, cm2)
        patches.update(p)
        style_src.update({t: (src, s) for t, s in ss.items()})
        for r, cells in ins.items():
            inserts.setdefault(r, []).extend(
                (col, val, (src, ref) if ref is not None else None) for col, val, ref in cells)
    # 화면 순서 — 양쪽에서 온 새 행이 섞여도 파일 끝에 화면에서 보던 순서대로 붙는다.
    inserts = {r: sorted(inserts[r], key=lambda t: t[0]) for r in sorted(inserts)}
    return patches, inserts, style_src


def _new_row_sources(matrix, row_meta3, decisions) -> dict:
    """가운데에 새로 들어갈 행 → 그 행의 '같음' 칸을 가져올 출처. 가져올 보이는 값이 하나도 없는 행은 넣지
    않는다. 칸마다 출처가 섞인 행은 가장 왼쪽 결정(보통 키)의 출처를 따른다."""
    first: dict = {}
    seen: set = set()
    for (r, c), src in decisions.items():
        if row_meta3[r][1] is not None:
            continue
        if r not in first or c < first[r][0]:
            first[r] = (c, src)
        if matrix[r][c][_SIDE_IDX[src] + 1] != "":
            seen.add(r)
    return {r: src for r, (_c, src) in first.items() if r in seen}


def deleted_rows3(matrix: list, row_meta3: list, decisions: dict) -> dict:
    """행 삭제가 되는 결정 → {화면 행: 가운데 파일에서 지울 행 번호(1부터)}(merge_build.deleted_rows 와 같은 규칙).
    양쪽이 함께 지운 행은 칸마다 출처가 달라도 된다 — 어느 쪽이든 '없음' 이다."""
    gone = {k for k, src in decisions.items() if row_meta3[k[0]][_SIDE_IDX[src]] is None}
    out: dict = {}
    for i in _SIDE_IDX.values():
        out.update(deleted_rows(DIR_A2B, _RowsAs2(matrix, i + 1), _MetaAs2(row_meta3, i), gone))
    return out


def expand_row_removals(matrix: list, row_meta3: list, cells, src: str) -> set:
    """한쪽이 **지운 행**을 그쪽 값으로 병합하면 그 행의 바뀐 칸을 전부 함께 고른다.

    지운 쪽 값은 모두 "" 라, 일부 칸만 가져오면 가운데에 반쪽짜리 빈 행이 남는다(2파일 v206 과
    같은 종류의 사고). 행이 통째로 비어야 저장 엔진이 '행 삭제'로 올린다.
    """
    i = _SIDE_IDX[src]
    out = set(cells)
    for r in {r for r, _c in cells}:
        meta = row_meta3[r] if r < len(row_meta3) else None
        if meta is None or meta[i] is not None or meta[1] is None:
            continue
        out.update((r, c) for c, cell in enumerate(matrix[r]) if cell[0] != "same")
    return out


# 병합 준비 한 번의 결과 — 걸 칸 · 풀 칸 · 거절한 행/칸과 이유. 화면은 이것을 그대로 적용하고 그대로 센다.
#   put        {(r, c): 출처}   걸 칸(이미 같은 결정이 있는 칸도 든다)
#   release    {(r, c)}        풀 칸 — 대상 값을 유지한다
#   kept_rows / dropped_rows   반대쪽 행 삭제를 풀어 남긴 행 / 반대쪽 새 행을 넣지 않기로 한 행
#   refused    {r}             행째로만 되는데 한 칸이라도 다른 준비에 물려 준비하지 않은 행
#   crossed / noop / bad       물려서 / 대상 값과 같아서 / 열이 없어서 뺀 (고른) 칸
#   open       {(r, c)}        새 행에서 사람이 고르게 남긴 충돌 칸
StagePlan = namedtuple("StagePlan", "put release kept_rows dropped_rows refused crossed noop bad open")


def plan_stage(p, src: str, picked, crossed, *, leave_conflicts: bool = False,
               settle: bool = False, key_col: int = -1) -> StagePlan:
    """고른 칸을 src 쪽 값으로 — **최종 칸 집합을 먼저 정하고, 그 집합으로 규칙을 검사한다.**

    예전엔 '같은 값이라 뺌 → 행째 확장 → 채우기' 순서라 확장으로 덧붙은 칸은 규칙을 안 탔고, 새 행에서 고른
    쪽이 빈칸인 칸은 먼저 빠진 뒤 제3 파일 값으로 채워졌다(v237 검수 three_way-01 · multi-1 · multi-2).

    p       : _Persp(대상을 가운데에 둔 모양 + 그 파일의 결정).
    crossed : (r, c) → 그 칸에서 두 파일이 받는 쪽이자 주는 쪽이 되나.
    · 대상에 없는 행은 src 의 행 전체 — src 가 빈칸이면 '빈칸' 도 결정으로 건다. 이미 결정된 다른 칸은 고른
      칸에 들어 있지 않으면 둔다. leave_conflicts(P4V)면 고르지 않은 충돌 칸은 사람 몫으로 남긴다. 단 키
      열(key_col)은 함께 건다 — 양쪽 키가 대소문자만 다르면 키도 충돌이라, 남기면 키가 빈 행이 저장됐다.
    · src 가 지운 행은 바뀐 칸 전체. 행째로만 되는 두 경우는 한 칸이라도 물려 있으면 행 전체를 거절한다.
    · src 값이 대상과 같은 칸에 반대쪽 결정이 있으면 푼다. 반대쪽이 지운 행이면 행째로, 반대쪽만 만든 새
      행이면 행 전체를(= 넣지 않음).
    · settle(P4V 결과)이면 '삭제 vs 수정' 에서 남긴 행의 값이 같은 충돌 칸도 함께 정리한다 — 결과는
      그대로인데 저장 때 '고르지 않은 충돌' 로 남아 진짜 충돌을 가렸다.
    """
    other = SRC_RIGHT if src == SRC_LEFT else SRC_LEFT
    vi = _SIDE_IDX[src] + 1
    out = StagePlan({}, set(), set(), set(), set(), set(), set(), set(), set())
    by_row: dict = {}
    for r, c in picked:
        by_row.setdefault(r, set()).add(c)
    for r in sorted(by_row):
        cols, row = by_row[r], p.matrix[r]
        decided = {c: d for c in range(len(row)) if (d := p.decision_of((r, c)))}
        has_t, has_s = p.row_meta[r][1] is not None, p.row_has(r, src)
        if not has_t and not has_s:
            if decided:
                out.release.update((r, c) for c in decided)
                out.dropped_rows.add(r)
            else:
                out.noop.update((r, c) for c in cols)
            continue
        if not (has_t and has_s):
            if has_t:                            # src 가 지운 행
                want = {c for _r, c in expand_row_removals(
                    p.matrix, p.row_meta, {(r, c) for c in cols}, src) if p.writable(c)}
            else:                                # 새 행 — 결정된 칸은 고른 칸일 때만 바꾼다
                want = {c for c, cell in enumerate(row) if cell[0] != S3_SAME and p.writable(c)
                        and (c in cols or c not in decided)}
                if leave_conflicts:
                    left = {c for c in want
                            if c not in cols and c != key_col and row[c][0] == S3_CONFLICT}
                    want -= left
                    out.open.update((r, c) for c in left)
            if any(crossed((r, c)) for c in want):
                out.refused.add(r)
                out.open.difference_update([k for k in out.open if k[0] == r])
                continue
            out.bad.update((r, c) for c in cols if not p.writable(c))
            out.put.update(((r, c), src) for c in want)
            continue
        got, same = set(), set()
        for c in cols:
            k = (r, c)
            if p.noop(k, src):
                same.add(c)
                if decided.get(c) == other:
                    out.release.add(k)
                else:
                    out.noop.add(k)
            elif p.unmergeable(k, src):
                out.bad.add(k)
            elif crossed(k):
                out.crossed.add(k)
            else:
                got.add(c)
        if not p.row_has(r, other) and (got or same):
            gone = {c for c, d in decided.items() if d == other}
            if gone:                             # 반대쪽 '행 삭제' 를 푼다 — 몇 칸만 비운 행이 남지 않게
                out.release.update((r, c) for c in gone - got)
                out.kept_rows.add(r)
                out.noop.difference_update([(r, c) for c in gone])
            if settle and got:
                got |= {c for c, cell in enumerate(row)
                        if cell[0] == S3_CONFLICT and cell[vi] == cell[2]
                        and (c not in decided or c in gone)
                        and not p.unmergeable((r, c), src) and not crossed((r, c))}
                out.release.difference_update([(r, c) for c in got])
        out.put.update(((r, c), src) for c in got)
    return out
