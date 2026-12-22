"""병합 패치 구성 — staged(병합 준비) 셀에서 파일 패치를 만드는 순수 로직.

Qt/파일 접근이 없어 단위테스트가 쉽다. 기존엔 StagedMergeWorker.run() 안에서 a2b/b2a
두 블록이 거의 동일하게 반복됐는데, direction 파라미터로 통합했다.
파일 쓰기(빈열 승격·XML 패치)는 여전히 xlsx_writer가 담당한다(여기선 '무엇을 쓸지'만 계산).
"""
from .constants import DIR_A2B, STATUS_SAME
from .xlsx_writer import _cell_ref


def _one_side_row(direction: str, row_meta, r: int):
    """그 행이 한쪽에만 있으면 'insert'(대상에 없음) / 'remove'(소스에 없음), 아니면 None."""
    a_orig, b_orig = row_meta[r] if r < len(row_meta) else (None, None)
    tgt, src = (b_orig, a_orig) if direction == DIR_A2B else (a_orig, b_orig)
    if tgt is None and src is not None:
        return "insert"
    if src is None and tgt is not None:
        return "remove"
    return None


def expand_whole_rows(direction: str, diff_matrix: list, row_meta: list, cells,
                      col_meta: list | None = None) -> set:
    """2파일 — **한쪽에만 있는 행**의 칸을 하나라도 고르면 그 행의 바뀐 칸 전부를 함께 고른다.

    · 대상 파일에 없는 행(소스에만 있음) — 칸 하나·열 머리글로 고른 칸만 새 행으로 붙이면 키
      없는 반쪽 행이 생겼다(검수 2026-12-21). 3파일과 같이 **행째로** 가져온다(ExcelMerge.md
      '받는 파일에 없는 행은 칸 하나만 골라도 행째로'). 대상에 없는 열은 쓸 자리가 없어 뺀다.
    · 소스에 없는 행(대상에만 있음) — 이 병합은 곧 '행 삭제' 다. 일부 칸만 비우면 반쪽 행이
      남으므로 행의 바뀐 칸 전부를 비워 저장 엔진이 행 삭제로 올리게 한다(3파일
      expand_row_removals 와 같은 규칙).
    준비 표시·저장 개수 안내가 실제로 쓰는 칸과 같도록 화면의 준비에도 이 결과를 쓴다.
    """
    out = set(cells)
    a2b = (direction == DIR_A2B)
    for r in {r for r, _c in cells}:
        if not (0 <= r < len(diff_matrix)):
            continue
        kind = _one_side_row(direction, row_meta, r)
        if kind is None:
            continue
        for c, cell in enumerate(diff_matrix[r]):
            if cell[0] == STATUS_SAME:
                continue
            if col_meta:
                if not (0 <= c < len(col_meta)):
                    continue
                a_col, b_col = col_meta[c]
                if (b_col if a2b else a_col) is None:
                    continue            # 대상에 없는 열 — 쓸 자리가 없다(열 삽입 미지원)
            out.add((r, c))
    return out


def deleted_rows(direction: str, diff_matrix: list, row_meta: list, cells) -> dict:
    """소스에 없는 행의 병합 = 행 삭제 → {화면 행: 받는 파일에서 지울 행 번호(1부터)}.

    저장 엔진의 빈 행 승격에 맡기면 안 된다. 로더는 오류값(#N/A 등)을 빈 글자로 읽어 그 칸이 준비에 들지
    않는데, 승격은 '아직 값이 있는 행' 으로 봐서 그 칸만 남은 반쪽 행을 남겼다. 받는 파일의 **보이는 값이
    모두** 준비에 든 행만 지운다 — 일부만 고른 준비는 예전처럼 고른 칸만 비운다. 양쪽에 있는 행은 넣지 않는다.
    """
    vi, mi = (2, 1) if direction == DIR_A2B else (1, 0)
    out = {}
    for r in {r for r, _c in cells}:
        if (r < len(diff_matrix) and _one_side_row(direction, row_meta, r) == "remove"
                and all(cell[vi] == "" or (r, c) in cells
                        for c, cell in enumerate(diff_matrix[r]))):
            out[r] = row_meta[r][mi] + 1
    return out


def new_row_blanks(direction: str, diff_matrix: list, row_meta: list, cells) -> set:
    """새 행에서 비교가 '같음' 이라 준비에 없는 칸 — 저장할 때 소스 좌표와 함께 넘긴다.

    빈 글자로 읽힌 칸이 진짜 빈칸인지 오류값(#N/A 등)인지는 저장 엔진이 소스 칸을 읽을 때 안다. 오류값이면
    그대로 옮기고 빈칸이면 쓰지 않는다(xlsx_writer._writes_value).
    """
    return {(r, c) for r in {r for r, _c in cells}
            if r < len(diff_matrix) and _one_side_row(direction, row_meta, r) == "insert"
            for c, cell in enumerate(diff_matrix[r]) if cell[0] == STATUS_SAME}


def whole_row_unstage(row_meta: list, cells, staged: dict) -> set:
    """준비를 풀 때도 행째로 — 한쪽에만 있는 행의 칸 하나를 풀면 그 행의 같은 방향 준비를
    모두 푼다(남기면 다시 반쪽 행이 된다). 3파일의 '새 행의 칸 하나를 풀면 행째 풀림' 과 같다."""
    out = set(cells)
    rows: set = set()           # 행째 풀 (행, 방향)
    seen: set = set()
    for (r, c) in cells:
        d = staged.get((r, c))
        if d is None or (r, d) in seen:
            continue
        seen.add((r, d))
        if _one_side_row(d, row_meta, r) is not None:
            rows.add((r, d))
    # 준비 전체는 **한 번만** 훑는다 — 칸마다 훑으면 새 행 600개 × 40열을 풀 때 25초 멈췄다(검수 보완 F4).
    if rows:
        out.update(k for k, v in staged.items() if (k[0], v) in rows)
    return out


def opposite_on_one_side_rows(direction: str, row_meta: list, cells, staged: dict) -> set:
    """한쪽에만 있는 행을 direction 으로 준비할 때 **같은 행의 반대 방향 준비** 칸들.

    한쪽 전용 행의 병합은 '행 복사' 아니면 '행 삭제' 둘 중 하나다. 행 삭제(B→A)로 준비했다가 같은 행을
    행 복사(A→B)로 바꾸면, 대상에 없는 열(그 쪽 전용 열) 칸은 확장에서 빠져 B→A 로 남았다. 저장은 그
    한 칸을 다시 행 삭제로 넓혀 행이 두 파일 모두에서 사라졌다(검수 보완 2회차 F4). 새 방향으로 준비할
    때 이 칸들을 함께 푼다."""
    rows = {r for r, _c in cells if _one_side_row(direction, row_meta, r) is not None}
    if not rows:
        return set()
    return {k for k, v in staged.items() if k[0] in rows and v != direction}


def build_side_patches(direction: str, diff_matrix: list, row_meta: list,
                       staged: dict, col_meta: list | None = None):
    """한 방향(direction)에 대한 파일 패치 구성물을 만든다.

    반환: (patches, insert_rows, style_src)
      patches     : {cell_ref: value}                 기존 셀 덮어쓰기(값)
      insert_rows : {display_r: [(col, value, src_ref)]}  대상에 행이 없어 새로 삽입할 행
      style_src   : {target_ref: source_ref}          덮어쓰기 셀의 소스 서식 좌표

    a_to_b: 대상=B(b_orig), 소스=A(a_orig), 값=a_val
    b_to_a: 대상=A(a_orig), 소스=B(b_orig), 값=b_val
    대상 원본 행이 없으면(반대쪽에 그 행이 없음) patches 대신 insert_rows에 넣는다.
    값으로 병합 — 수식이 아닌 diff_matrix의 계산값을 기록.

    ★ 행과 마찬가지로 **열도 화면 번호가 곧 파일 번호가 아니다.** col_meta 가 있으면
    화면 열 → 그 side 의 파일 열로 옮겨서 좌표를 만든다. 이 변환을 빼먹으면 A 의 값이
    B 의 엉뚱한 열에 들어간다 — 그리고 '의도한 자리에 의도한 값' 이라 셀 단위 검증은
    통과한다(시트 전수 대조가 잡는다). col_meta 가 없으면 화면 열 = 파일 열(예전 그대로).

    **한쪽에만 있는 열** 은 이렇게 다룬다.
      · 대상에 그 열이 없으면 언제나 건너뛴다 — 쓸 자리가 없다. 열 삽입은 그 오른쪽
        모든 셀 참조·수식·서식을 밀어서 행 삽입과는 비교가 안 되게 위험하므로 지원하지
        않는다.
      · 소스에 그 열이 없으면 **행이 양쪽에 있을 때만** 건너뛴다. 쓸 값이 "" 라 대상의
        멀쩡한 열을 비우게 되는데, 열은 그 결과가 열 하나를 통째로 지우는 것이라
        되돌리기 어렵다. 손대지 않고 눈에 보이게 둔다(헤더가 연초록으로 뜬다).
      · ★ 그 행이 **대상에만 있으면**(소스에 없는 행) 이 병합은 곧 '행 삭제' 다. 그때는
        한쪽 전용 열까지 비워야 행이 통째로 비고 삭제로 승격된다. 여기서 건너뛰면 그
        열만 값이 남아 **반쪽짜리 빈 행**이 남는다 — v206 과 같은 종류의 사고다.
    """
    a2b = (direction == DIR_A2B)

    def cols_of(c):
        """화면 열 c → (대상 파일 열, 소스 파일 열). 없으면 None."""
        if not col_meta:
            return c, c
        if not (0 <= c < len(col_meta)):
            return None, None
        a_col, b_col = col_meta[c]
        return (b_col, a_col) if a2b else (a_col, b_col)

    cells = {k for k, v in staged.items() if v == direction}
    patches: dict[str, str] = {}
    insert_rows: dict[int, list[tuple]] = {}
    style_src: dict[str, str] = {}

    # 화면 순서대로 — insert_rows 의 순서가 곧 파일 끝에 붙는 순서다. 집합 순서로 돌면
    # 표시 행 {3, 10, 4097, 5000} 이 k5000, k4097, k10, k3 순으로 붙었다(검토 실측).
    for r in sorted({rr for (rr, _c) in cells}):
        row = diff_matrix[r]
        a_orig, b_orig = row_meta[r] if r < len(row_meta) else (None, None)
        tgt_orig = b_orig if a2b else a_orig   # 쓸 대상 원본 행
        src_orig = a_orig if a2b else b_orig   # 서식 소스 원본 행
        row_cells = [c for c in range(len(row)) if (r, c) in cells]
        # 소스에 그 행이 없다 = 이 병합은 '대상에서 행을 지운다' 는 뜻.
        row_removal = (src_orig is None and tgt_orig is not None)
        for c in row_cells:
            tgt_col, src_col = cols_of(c)
            if tgt_col is None:
                continue               # 대상에 없는 열 — 쓸 자리가 없다
            if src_col is None and not row_removal:
                continue               # 소스에 없는 열 — 멀쩡한 열을 비우지 않는다
            _, a_val, b_val = diff_matrix[r][c]
            val = a_val if a2b else b_val
            sref = (_cell_ref(src_orig, src_col)
                    if (src_orig is not None and src_col is not None) else None)
            if tgt_orig is not None:
                tref = _cell_ref(tgt_orig, tgt_col)
                patches[tref] = val
                if sref is not None:
                    style_src[tref] = sref
            else:
                insert_rows.setdefault(r, []).append((tgt_col, val, sref))

    return patches, insert_rows, style_src
