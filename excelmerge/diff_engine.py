"""diff 엔진 — 키 열 기반/행 순서 기반 비교 (excel_diff_merge.py에서 분리)."""
from collections import Counter
from itertools import zip_longest

from .constants import STATUS_SAME, STATUS_ADDED, STATUS_MODIFIED, ErrorText


def match_key(value) -> str:
    """행을 맞출 때 쓰는 키 — 대소문자를 무시한다.

    게임 데이터 TextID 는 같은 키인데 대소문자만 다르게 적힌 경우가 많다(심즈 MTF 와 빌드
    추출본 비교에서 26건). 그대로 비교하면 같은 행이 '삭제 + 신규'로 갈라져 신규 수가 부풀고,
    병합하면 같은 키 행이 하나 더 생긴다. 맞춘 뒤 키 칸의 대소문자 차이는 칸 변경으로 보인다.
    한 파일에 대소문자만 다른 키가 둘 이상 있으면 그 키는 접지 않는다(split_case_keys · row_key).
    오류 칸(#N/A …)은 키가 될 수 없다 — 빈 키로 본다(글자로 적힌 '#N/A' 는 키다).
    """
    if isinstance(value, ErrorText):
        return ""
    return value.casefold() if isinstance(value, str) else value


def split_case_keys(*key_lists) -> frozenset:
    """대소문자가 **서로 다른 키를 가르는** 키들(접은 모양) — 어느 파일이든 대소문자만 다른 키가 둘 이상 있는 것.

    CRM 레코드 ID · base64 코드 · 부품 번호 · 리눅스 경로는 'AbC' 와 'aBc' 가 다른 항목이다. 이런 키까지 접으면
    둘째 항목이 중복 키가 돼 그 수정이 엉뚱한 행과 비교됐다. 그래서 **정확히 같은 키를 먼저** 맞추고, 접은
    모양이 파일마다 하나뿐이라 헷갈릴 수 없는 키만 대소문자를 무시하고 맞춘다. 되풀이되는 키는 표기가
    하나뿐이면 헷갈리지 않으므로 행 수가 아니라 표기 수를 센다.
    """
    out: set = set()
    for keys in key_lists:
        raw = set(keys)
        folds = [match_key(k) for k in raw]
        if len(set(folds)) != len(folds):
            out.update(k for k, n in Counter(folds).items() if n > 1 and k != "")   # "" = 빈 칸 · 오류 칸
    return frozenset(out)


def row_key(value, split=frozenset()):
    """행을 맞추는 키 — split_case_keys 가 가린 키는 적힌 그대로, 나머지는 대소문자를 무시한다.
    2파일(compute_diff)과 3파일(diff3_engine)이 같은 규칙을 쓴다."""
    k = match_key(value)
    return value if k in split else k


_KEY_SEP, _KEY_ESC = "\x1f", "\x1e"


def key_cols(key_col) -> tuple:
    """키 인수(정수 · None · 음수 · 열 목록) → 열 튜플. 없으면(행 순서) (). 받은 순서를 지키고 겹친 열은 한 번만."""
    if key_col is None:
        return ()
    if isinstance(key_col, int):
        return (key_col,) if key_col >= 0 else ()
    return tuple(dict.fromkeys(c for c in key_col if c >= 0))


def one_key(key_col):
    """키 인수의 표준 모양 — 열 하나는 정수, 없으면(행 순서) -1, 둘 이상만 튜플. 키가 하나인 비교는 정수가 다녀
    묶은 키를 모르던 때와 같은 길을 간다."""
    t = key_cols(key_col)
    return -1 if not t else t[0] if len(t) == 1 else t


def join_key(parts) -> str:
    """키 열이 여럿인 행의 칸 값들 → 묶은 키 글자. 오류 칸은 빈 칸으로 보고, 모두 비면 빈 키("")다.

    튜플 대신 글자로 만든다 — 튜플 식별자는 '내용으로 짝지은 행' 이라는 뜻이라(diff3_engine._row_ids) 키로 맞춘
    행이 모두 불확실한 짝으로 읽힌다. 맨 앞이 늘 구분자여서 앞에 붙는 다른 표식(\\x00 설명 행 · \\x01 JSON 의 표 밖
    항목)과 겹치지 않는다. 경계는 구분자로 적는다 — 칸의 길이를 적으면 대소문자를 접을 때(ß → ss) 길이가 달라져
    같은 키가 갈라진다. 값에 든 구분자는 바꿔 적어 ('a', 'bc') 와 ('ab', 'c') 처럼 서로 다른 칸들이 같은 글자가 되지
    않게 한다."""
    vals = ["" if isinstance(v, ErrorText) else v for v in parts]
    if not any(vals):
        return ""
    s = _KEY_SEP + _KEY_SEP.join(vals)
    if _KEY_ESC in s or s.count(_KEY_SEP) != len(vals):
        s = _KEY_SEP + _KEY_SEP.join(
            [v.replace(_KEY_ESC, _KEY_ESC + "0").replace(_KEY_SEP, _KEY_ESC + "1") for v in vals])
    return s


def body_keys(data: list, kc, n_head: int) -> list:
    """본문 행 [(원본 행 번호, 행, 적힌 그대로의 키)] — 값이 하나도 없는 행은 뺀다. kc: 그 파일의 키 열(여럿이면
    튜플 — 키는 join_key 의 글자이고, 일부 칸만 비면 그대로 키다).
    JSON 의 표 밖 항목(loaders.JsonTable)은 어느 열이 키든 경로로 맞추고, 앞에 표식을 붙여 레코드와 짝짓지 않는다."""
    out = []
    extra = len(data) - getattr(data, "extra_rows", 0)
    joined = isinstance(kc, tuple)
    for i, row in enumerate(data[n_head:], start=n_head):
        if i >= extra:
            out.append((i, row, "\x01" + row[data.path_col]))
            continue
        if joined:
            k = join_key([row[c] if c < len(row) else "" for c in kc])
        else:
            k = row[kc] if (kc is not None and kc < len(row)) else ""
        if isinstance(k, ErrorText):
            k = ""                     # 오류 칸은 키가 아니다(행은 비교에 남는다)
        if k == "" and not any(v != "" for v in row):
            continue
        out.append((i, row, k))
    return out


def name_text(value) -> str:
    """머리글 칸의 열 이름 — 앞뒤 공백을 뗀다. 오류 칸은 이름이 아니다(빈 칸으로 본다)."""
    return "" if isinstance(value, ErrorText) else str(value).strip()


def count_changed(diff_matrix: list, excluded_cols=None) -> int:
    """diff 매트릭스에서 'same'이 아니고 제외 열이 아닌 셀 수를 센다(O(R×C)).

    ★ 실행 경로에서는 더 이상 쓰지 않는다 — 세는 일은 count_changed_masked 가
      비트마스크로 처리한다(6328행 x 71열: 47ms -> 0.5ms). 이 함수는 '변경 셀'의
      **정의를 그대로 적어 둔 정본**으로 남겨 마스크 경로를 대조하는 데 쓴다
      (tests/test_row_change_masks.py). 정의를 바꿀 일이 생기면 여기와
      row_change_masks 를 함께 고쳐야 한다.
    """
    excl = excluded_cols or set()
    return sum(
        1
        for row in diff_matrix
        for c, (st, *_) in enumerate(row)
        if st != STATUS_SAME and c not in excl
    )


def row_change_masks(diff_matrix: list) -> list:
    """행별 '변경된 열' 비트마스크 — 비트 c 가 1이면 그 행 c 열이 same 이 아니다.

    변경 행 판정(변경점만 보기 필터 / 미니맵 / 변경점 이동 / 변경 셀 수)이 모두 행마다
    `any(st != SAME for c, (st, *_) in enumerate(row) if c not in excl)` 로 O(C) 튜플
    언패킹을 되풀이했다. 마스크를 한 번 만들어 두면 제외 열을 반영한 판정이
    `masks[r] & keep_mask(...)` 정수 연산 하나로 끝난다 — 실측 94~126배
    (6328행 x 71열: 미니맵 122ms→1.3ms, 필터 스캔 66ms→0.5ms).

    O(R x C) 스캔이므로 DiffWorker(백그라운드)가 매트릭스와 함께 만든다(6328x71 에서 32ms).

    ★ 매트릭스의 파생 상태다 — status 를 바꾸는 쪽은 마스크도 함께 갱신해야 한다.
      diff_view 는 그 갱신을 _set_matrix_cell() 한 곳에 묶어 둔다.
    """
    masks = []
    for row in diff_matrix:
        m = 0
        for c, cell in enumerate(row):
            if cell[0] != STATUS_SAME:
                m |= 1 << c
        masks.append(m)
    return masks


def keep_mask(cols: int, excluded_cols=None) -> int:
    """제외 열을 뺀 '검사 대상 열' 비트마스크 — row_change_masks 결과와 AND 해서 쓴다."""
    m = (1 << cols) - 1
    for c in (excluded_cols or ()):
        if 0 <= c < cols:
            m &= ~(1 << c)
    return m


def count_changed_masked(masks: list, keep: int) -> int:
    """마스크 기반 변경 셀 수 — count_changed 와 결과가 같아야 한다(테스트로 고정)."""
    return sum((m & keep).bit_count() for m in masks)


def count_dropped_key_rows(a_data: list, b_data: list, key_col: int | tuple, key_row: int = 0,
                           col_meta: list | None = None) -> int:
    """키가 비었거나 중복인 본문 행 수(A+B 합산). 이 행들은 빠지지 않고 **내용으로** 짝지어진다.

    짝이 틀릴 수 있으므로 사용자에게 그 수를 알린다. 같은 키의 첫 행은 세지 않고, 값이 하나도 없는 행은
    비교 대상이 아니라 세지 않는다. ROW 순서(key_col == -1)면 0. 키 열이 여럿이면 모든 키 칸이 같은 행이 중복이고,
    모든 키 칸이 비어야 빈 키다.
    key_row: 헤더 행 인덱스 — 행 0..key_row(프리앰블+헤더)는 본문에서 제외한다.

    ★ key_col 은 **화면 열**이다. 열을 이름으로 맞춘 비교에서는 두 파일의 키 열 번호가
    다를 수 있으므로 col_meta 로 side 별 파일 열을 풀어 쓴다. 이 변환을 빼먹으면 엉뚱한
    열의 중복을 세서, 실제로는 멀쩡한 비교에 경고가 뜬다(그 반대도 된다).
    col_meta 가 없으면 화면 열 = 양쪽 파일의 같은 열(예전 그대로)."""
    key_col = one_key(key_col)
    if key_col == -1:
        return 0

    a_key, b_key = file_keys(usable_col_meta(col_meta, key_col), key_col)
    n_head = (key_row if key_row and key_row > 0 else 0) + 1  # 본문 시작 = 헤더 다음 행
    sides = [[k for _i, _r, k in body_keys(d or [], kc, n_head)]
             for d, kc in ((a_data, a_key), (b_data, b_key))]
    split = split_case_keys(*sides)
    total = 0
    for keys in sides:
        named = [row_key(k, split) for k in keys if k != ""]
        total += len(keys) - len(set(named))
    return total


def column_tags(names) -> list:
    """헤더 이름 목록 → 열마다 (이름, 그 이름의 몇 번째). 0부터 센다.

    같은 이름 열('#' 주석 열이 한 시트에 아홉 개씩)을 구분하는 식별자다. 열 매칭
    (match_columns)과 파일별 '검사 제외 열' 기억(DiffView._display_col_ids)이 **같은 규칙**을
    써야, 기억해 둔 열이 비교에서 짝지은 바로 그 열을 가리킨다.
    """
    seen: dict = {}
    out = []
    for n in names:
        i = seen.get(n, 0)
        seen[n] = i + 1
        out.append((n, i))
    return out


def match_columns(a_data: list, b_data: list, key_row: int = 0,
                  unnamed_tail: bool = True) -> list | None:
    """헤더 이름으로 열을 맞춘 col_meta. 이름으로 맞출 수 없으면 None(= 위치 기준).

    **왜 필요한가.** 행은 키로 맞추면서 열은 번호로만 비교했다. 그래서 누가 B 중간에
    열 하나를 끼우면 그 오른쪽 전부가 '변경' 으로 뜨고, 그 상태로 병합하면 A 의 값이
    B 의 엉뚱한 열에 들어간다(실측: ID/NAME/VALUE 에 GRADE 를 끼우자 9개 셀이 변경으로
    잡히고, 병합 시 등급 열이 무기 이름으로 덮였다). 저장 검증도 통과한다 — 의도한
    자리에 의도한 값을 썼으니까.

    반환:
      [(a_col, b_col), ...]  — 화면 열 순서대로. None 은 그 파일에 없는 열.
      None                   — 이름으로 맞출 수 없어 호출부가 위치 기준을 써야 함.

    표시 순서는 **A 가 뼈대**다. B 에만 있는 열은 B 에서의 제자리(다음 공통 열 바로 앞)에
    끼운다 — 신규 행을 B 위치에 끼우는 규칙과 같다. 뒤에 공통 열이 없으면 맨 뒤로 간다.

    이름으로 맞추지 않는 경우(그대로 위치 기준):
      · 한쪽 파일이 비었거나 key_row 가 그 파일의 행 범위를 벗어난다.
      · 헤더에 빈 칸이 있다 — 이름이 없으면 맞출 수가 없다(꼬리의 빈 칸은 떼고 본다). 단 두 파일의
        열 수가 다르면 아래 '병합된 머리글' 규칙으로 맞추고, 2행 아래의 키 행에서 왼쪽만 똑같이 비었으면
        (B열에서 시작하는 표) 그 열을 떼고 맞춘다(_pairs_past_blank_columns).
    이 판정은 **보수적**이다. 애매하면 지금 동작(위치 기준)을 유지한다.

    **병합된 머리글.** 두 단 머리글에서 '2024' 를 두 칸 병합하면 둘째 칸은 빈 칸으로 읽힌다. 위치로 맞추면
    한쪽이 열 하나만 끼워도 그 오른쪽이 모두 밀려, 고른 값이 옆 연도에 저장됐다. 그래서 두 파일의 **열 수가
    다를 때만** 빈 칸을 '왼쪽 이름 다음의 몇 번째 빈 칸' 으로 부른다. 열 수가 같으면 빈 머리글을 채운 것
    ('' → 'Note')일 수 있어 위치 기준을 유지하고, 그렇게 맞춰도 밀린 열이 없으면 역시 위치 기준이다.

    **머리글 행이 없는 파일.** 첫 데이터 행이 열 이름 노릇을 해서, 그 행의 한 칸만 고쳐도 열이 통째로 갈라지거나
    다른 열과 짝지어졌다. 두 파일의 열 수가 같은데 이름 짝이 자리와 다르면 데이터로 확인해, 같은 자리끼리가
    뚜렷이 더 잘 맞을 때만 위치로 맞춘다(_check_positions). 비등하면 이름 짝을 유지한다.

    **같은 이름이 여럿일 때.** 예전엔 이것도 포기 조건이었다. 그런데 실제 데이터에서
    열 매칭이 꺼지는 79개 파일 중 **78개가 이 이유** 단 하나였다 — '#X' 는 바로 왼쪽 열의
    주석 열이라 한 시트에 '#' 가 아홉 개씩 있다(57개 파일 '#', 26개 '#Desc').
    그래서 **그 이름의 몇 번째냐** 로 구분한다 — A 의 n번째 '#' 는 B 의 n번째 '#' 와 맞춘다.

    중복 이름 사이에 같은 이름이 **끼어들면** 그 오른쪽 착은 한 칸씩 밀려 짝이 틀린다
    (A: #a #b / B: #a #새것 #b → A의 2번째가 B의 '#새것' 에 붙는다). 다만 위치 기준은 같은
    어긋남을 저지르면서 **그 오른쪽의 멀줦한 열까지 전부** 밀린다. 더 나빠지지 않는다.

    **이름 없는 꼬리 열.** 헤더 행 꼬리의 빈 칸은 이름이 없어 짝지을 수 없지만, 그 아래에
    값이 있으면 열이다. 예전엔 통째로 떼어 비교에서 빠졌다 — 1행이 제목 한 칸뿐인 매뉴얼
    시트는 A열만 남아 '변경 0개'로 보였다(검수 실측). unnamed_tail(기본)이면 이름 있는 마지막
    열 다음부터 k 번째 열끼리 위치로 짝지어 맨 뒤에 붙인다(양쪽 다 그 자리를 가진다 — 값이
    없는 쪽도 빈 칸으로 쓸 수 있다). 값이 하나도 없는 꼬리는 열이 아니다.
    3파일(match_columns3)은 세 파일을 함께 보고 꼬리를 따로 붙이므로 끈다. 병합된 머리글 규칙도 2파일에만
    쓴다 — 3파일은 자동 병합이 걸려 있어 짐작한 짝을 쓰지 않는다. 머리글을 알아볼 수 없을 때 내용으로 맞추는
    것(_shifted_by_content)도 같다.
    """
    found = _match_columns(a_data, b_data, key_row, unnamed_tail)
    pairs = found[0] if found else None
    if unnamed_tail:
        return (_shifted_by_content(a_data, b_data, key_row, pairs) or pairs
                or _pairs_past_blank_columns(a_data, b_data, key_row))
    return pairs


def column_doubt(a_data: list, b_data: list, key_row: int = 0) -> bool:
    """3파일용 — 이름으로 맞춘 열이 데이터와 어긋나는데 위치로 맞추기에도 확실하지 않거나, 열 수가 다른가
    (자동 병합 제외)."""
    found = _match_columns(a_data, b_data, key_row, False) or _match_columns(a_data, b_data, key_row, False, True)
    if not found:
        return False
    return found[1] or _names_contradicted(a_data, b_data, key_row if (key_row and key_row > 0) else 0, found[0])


def _two_line_names(data, kr) -> list | None:
    """두 줄 머리글의 열 이름 [(윗줄 묶음 이름, 키 행의 이름)] — '2024' 아래 '수량', '2025' 아래 '수량' 을 가른다.
    키 행이 비고 윗줄에만 이름이 있는 열(세로 병합)은 그 이름을 쓴다. 이름이 겹치거나 없는 열이 있으면 None."""
    low, up = ([name_text(v) for v in (r or [])] for r in (data[kr], data[kr - 1]))
    if sum(1 for v in up if v) < 2:
        return None                       # 묶음 줄이 아니라 제목이다
    n = max((c + 1 for r in (low, up) for c, v in enumerate(r) if v), default=0)
    out, group = [], ""
    for c in range(n):
        name, over = (r[c] if c < len(r) else "" for r in (low, up))
        group = over or group
        out.append((group if name else over, name))
    return out if ("", "") not in out and len(set(out)) == len(out) else None


def _match_columns(a_data, b_data, key_row, unnamed_tail, blanks3=False):
    """match_columns 의 본체 → (열 짝, 의심스러운가) 또는 None. blanks3: 3파일에서 세 파일의 열 수가 달라 빈 머리글이
    있어도 확실한 이름(두 줄 머리글 · 앞쪽에 같은 수만큼 빈 칸)으로 맞춘다."""
    kr = key_row if (key_row and key_row > 0) else 0
    if not a_data or not b_data or kr >= len(a_data) or kr >= len(b_data):
        return None

    def keys(row, blanks=False):
        """그 헤더 행의 열 식별자 [(이름, 몇 번째), ...]. 맞출 수 없으면 None.
        blanks 면 빈 칸을 ("", 왼쪽 이름 열의 식별자, 몇 번째 빈 칸) 으로 부른다."""
        out = [name_text(v) for v in (row or [])]
        while out and out[-1] == "":     # 꼬리의 빈 칸은 열이 아니다
            out.pop()
        if not out or ("" in out and not blanks):   # 가운데 빈 헤더 → 맞출 수 없다
            return None
        tags = column_tags(out)          # 같은 이름은 나온 순서로 구분한다
        if blanks:
            prev, n = None, 0
            for i, t in enumerate(tags):
                prev, n = (prev, n + 1) if t[0] == "" else (t, 0)
                if n:
                    tags[i] = ("", prev, n)
        return tags

    def width(data, named):
        return max(named, _last_value_col(data, named) + 1)

    a_keys = keys(a_data[kr])
    b_keys = keys(b_data[kr])
    blanks = a_keys is None or b_keys is None
    if kr and (blanks or any(n for keyed in (a_keys, b_keys) for _t, n in keyed)):
        # 두 줄 머리글 — 한쪽이 열을 더하기만 했을 때(좁은 쪽 이름이 넓은 쪽에 차례대로 다 있음)만 쓴다
        a_two, b_two = _two_line_names(a_data, kr), _two_line_names(b_data, kr)
        if a_two and b_two and (blanks3 or width(a_data, len(a_two)) != width(b_data, len(b_two))):
            small, large = sorted((a_two, b_two), key=len)
            if [t for t in large if t in set(small)] == small:
                a_keys, b_keys, blanks = a_two, b_two, False
    if blanks and blanks3:
        a_tags, b_tags = keys(a_data[kr], True), keys(b_data[kr], True)
        lead = [[t for t in tags or () if t[0] == ""] for tags in (a_tags, b_tags)]
        if lead[0] and lead[0] == lead[1] and all(t[1] is None for t in lead[0]):
            a_keys, b_keys, blanks = a_tags, b_tags, False
    if blanks:
        a_keys, b_keys = keys(a_data[kr], True), keys(b_data[kr], True)
        if (not unnamed_tail or a_keys is None or b_keys is None
                or width(a_data, len(a_keys)) == width(b_data, len(b_keys))):
            return None

    a_index = {n: i for i, n in enumerate(a_keys)}
    b_index = {n: i for i, n in enumerate(b_keys)}

    # B 전용 열을 어느 공통 열 앞에 끼울지 — compute_diff 의 신규 행 규칙과 같은 모양.
    inserts: dict[tuple, list[tuple]] = {}
    pending: list[tuple] = []
    for n in b_keys:
        if n in a_index:
            if pending:
                inserts.setdefault(n, []).extend(pending)
                pending = []
        else:
            pending.append(n)
    tail = pending

    col_meta: list[tuple] = []
    for i, n in enumerate(a_keys):
        for bn in inserts.get(n, ()):
            col_meta.append((None, b_index[bn]))
        col_meta.append((i, b_index.get(n)))
    for bn in tail:
        col_meta.append((None, b_index[bn]))
    if blanks and all(a == b for a, b in col_meta if a is not None and b is not None):
        return None                      # 밀린 열이 없다 — 위치 기준 그대로
    na, nb = len(a_keys), len(b_keys)
    extra = max(_last_value_col(a_data, na) - na + 1, _last_value_col(b_data, nb) - nb + 1, 0)
    named, full = col_meta, col_meta + [(na + k, nb + k) for k in range(extra)]
    if unnamed_tail:
        col_meta = full
    if blanks or all(a == b for a, b in named):
        return col_meta, False
    w = width(a_data, na)
    if w != width(b_data, nb):
        return col_meta, False
    fits, sure = _check_positions(a_data, b_data, kr, w, full)
    if unnamed_tail:
        return ([(c, c) for c in range(w)] if fits or (sure and fits is False) else col_meta), False
    # 3파일 — 확실할 때만 위치로 맞추고, 그렇지 않으면 사람이 보게 한다. 이름 없는 꼬리 열은 세 파일을 함께
    # 보는 쪽(match_columns3)이 붙이므로 이름 있는 열 수가 같아야 위치 짝을 쓸 수 있다.
    if fits and sure and na == nb:
        return [(c, c) for c in range(na)], False
    return col_meta, fits is not False


def _pairs_past_blank_columns(a_data, b_data, kr: int):
    """제목 줄 아래의 두 표가 모두 같은 열(B열 · C열)에서 시작해 머리글 왼쪽만 빈 칸일 때 — 빈 열과 제목 줄을 떼고 이름으로
    맞춘 열 짝. 밀린 열이 없으면 None(위치 그대로)."""
    if not kr or kr < 0 or kr >= len(a_data) or kr >= len(b_data) or a_data[kr] == b_data[kr]:
        return None
    lead = [next((c for c, v in enumerate(d[kr]) if name_text(v)), 0) for d in (a_data, b_data)]
    if not lead[0] or lead[0] != lead[1]:
        return None
    n = lead[0]
    pairs = match_columns(*([r[n:] for r in d[kr - 1:]] for d in (a_data, b_data)), 1)
    if not pairs or all(a == b for a, b in pairs if a is not None and b is not None):
        return None
    # 뗀 열과, 제목 줄에만 값이 있는 오른쪽 열도 화면에 남긴다
    pairs = [(c, c) for c in range(n)] + [tuple(None if c is None else c + n for c in t) for t in pairs]
    rest = (range(max(t[i] for t in pairs if t[i] is not None) + 1, _last_value_col(d, 0) + 1)
            for i, d in enumerate((a_data, b_data)))
    return pairs + list(zip_longest(*rest))


class ContentPairs(list):
    """이름이 아니라 내용으로 맞춘 열 짝(_shifted_by_content) — 상태바 안내가 구분한다."""


def _shifted_by_content(a_data, b_data, key_row, pairs):
    """머리글을 알아볼 수 없고 두 파일의 열 수가 다를 때 — 한쪽이 **열을 끼우기만** 했으면 내용으로 맞춘 열 짝.

    이름으로 맞추지 못한 열은 자리끼리 짝지어져, 끼운 열의 오른쪽 값이 모두 다른 열에 저장됐다(제목 줄 수가 다른
    보고서 · 머리글 없는 목록). 앞쪽 열 가운데 값이 가장 고유한 열로 행을 맞추고, 좁은 쪽 열마다 넓은 쪽의 어느
    열과 값이 같은지 본다. 다음을 모두 지킬 때만 쓰고, 하나라도 애매하면 None(예전 그대로)이다.
      · 이름으로 맞춘 결과가 믿을 만하면(이름 없는 열이 없고 같은 이름이 넉넉함) 보지 않는다. 이름 있는 열의 짝과 어긋나도 쓰지 않는다.
      · 첫 열은 첫 열과 같다(키 열은 그대로다).
      · 열마다 뚜렷이 같은 열이 하나뿐이고 나머지 후보는 다르다. 늘 같은 값인 열은 그 값으로만 된 후보가 하나뿐일
        때만 센다. 그렇게 정하지 못한 열(빈 열 · 많이 고친 열)은 양옆이 같은 폭으로 밀렸을 때만 함께 민다 —
        어디에 끼웠는지 정할 수 없으면 쓰지 않는다.
    """
    kr = key_row if (key_row and key_row > 0) else 0
    if not a_data or not b_data or kr >= len(a_data) or kr >= len(b_data):
        return None

    def named(row):
        names = [name_text(v) for v in row]
        while names and names[-1] == "":
            names.pop()
        return len(names)
    na, nb = named(a_data[kr]), named(b_data[kr])
    trusted = []
    if pairs:
        trusted = [(a, b) for a, b in pairs if a is not None and b is not None and a < na and b < nb]
        tail = any((a is not None and a >= na) or (b is not None and b >= nb) for a, b in pairs)
        if 4 * len(trusted) <= min(na, nb) and na > 1 and nb > 1:
            trusted = []                      # 이름이 거의 겹치지 않는다 — 머리글 행이 아니라 데이터 행이다
        elif not tail:
            return None
    if any(getattr(d, "extra_rows", 0) for d in (a_data, b_data)):
        return None
    wa, wb = _last_value_col(a_data, 0) + 1, _last_value_col(b_data, 0) + 1
    n, more = min(wa, wb), abs(wa - wb)
    if not more or n < 2 or more > 8 or n * (more + 1) > 2000:
        return None
    rows = a_data[kr + 1:], b_data[kr + 1:]
    joined = _joined_rows(*rows, [(c, c) for c in range(n)], 300)
    if joined is None or len(joined[0]) < 5:
        return None
    small, large = joined if wa < wb else joined[::-1]
    large_cols = [_column(large, c) for c in range(n + more)]
    shift: list = []                          # 좁은 쪽 열마다 밀린 폭. None = 이 열만으로는 모른다
    for c in range(n):
        own = _column(small, c)
        fit = [_agreement(own, large_cols[c + k]) for k in range(more + 1)]
        best = max(range(more + 1), key=lambda k: 1 if fit[k] is None else fit[k])
        rest = max((1 if v is None else v for k, v in enumerate(fit) if k != best), default=0)
        if fit[best] is None:                 # 양쪽 다 늘 같은 값
            sure = own[0] != "" and rest < 0.5
        else:
            sure = (fit[best] >= 0.8 and rest < 0.5) or (fit[best] >= 0.5 and rest < 0.2 and len(own) >= 10)
        shift.append(best if sure else None)
    if shift[0] != 0 or 2 * shift.count(None) > n:
        return None
    left = 0
    for c in range(n):
        if shift[c] is None:
            right = next((s for s in shift[c + 1:] if s is not None), more)
            if right != left:
                return None                   # 이 열의 어느 쪽에 끼웠는지 알 수 없다
            shift[c] = left
        elif shift[c] < left:
            return None
        left = shift[c]
    if not left:
        return None                           # 맨 끝에 더한 것뿐이다
    at = {c + s: c for c, s in enumerate(shift)}
    out = ContentPairs((at.get(c), c) if wa < wb else (c, at.get(c)) for c in range(n + more))
    if trusted and any(None not in t and (t[0] < na) != (t[1] < nb) for t in out):
        return None                           # 이름 있는 열을 이름 없는 열과 짝지었다 — 머리글을 믿는다
    return None if any(t not in out for t in trusted) else out


_FIT_ROWS = 2000            # 열 짝을 데이터로 확인할 때 견주는 행 수 상한


def _check_positions(a_data, b_data, kr, width, pairs):
    """열 수가 같은 두 파일에서 **같은 자리끼리가 이름 짝보다 뚜렷이 잘 맞는가** → (판정, 확실한가).

    판정: True = 자리가 다른 열 모두에서 위치가 낫다 / None = 일부 열만 낫다 / False = 아니다.
    이름 짝과 위치 짝이 같은 열(예: 키 열) 가운데 값이 가장 고유한 열로 행을 맞추고, 짝마다 값이 같은 정도를
    **우연히 같을 몫을 뺀** 비율(_agreement)로 잰다 — 거의 0 인 플래그 열끼리는 상관없는 열이어도 대부분
    같아 보이기 때문이다. 늘 같은 값인 열은 근거가 되지 않는다. 한쪽에만 있는 열로 갈라진 짝은 '맞지 않음'(0)
    으로 센다. 동점이면 이름 짝을 따른다 — 값이 똑같은 두 열을 맞바꾼 것일 수 있다.
    (False, True) 는 자리가 다른 열이 모두 양쪽에서 늘 같은 값인데 이름 짝이 열을 한쪽 전용으로 가른 경우다 —
    플래그 열의 이름이나 첫 행의 한 칸만 바뀐 것이라 2파일은 위치로 맞춘다.
    """
    same = [a for a, b in pairs if a == b]
    moved = sorted(set(range(width)) - set(same))
    if not moved or not same:
        return False, False

    joined = _joined_rows(a_data[kr + 1:], b_data[kr + 1:], [(c, c) for c in same], _FIT_ROWS)
    if joined is None:
        return False, False
    ra, rb = joined
    n = len(ra)

    def kappa(a, b):
        return _agreement(_column(ra, a), _column(rb, b))
    by_a = {a: b for a, b in pairs if a is not None and b is not None}
    by_b = {b: a for a, b in by_a.items()}
    good = bad = unsure = 0
    for c in moved:
        k = kappa(c, c)
        if k is None:
            unsure += 1
            continue
        names = [kappa(c, by_a[c])] if c in by_a else []
        names += [kappa(by_b[c], c)] if c in by_b else []
        if k >= (0.5 if n >= 10 else 0.3) and k > max([v or 0 for v in names], default=0) + 0.25:
            good += 1
            unsure += k < 0.8
        else:
            bad += 1
    if not good:
        return False, not bad and any(c not in by_a or c not in by_b for c in moved)
    return (None if bad else True), not (bad or unsure)


def _column(rows, c) -> list:
    return [r[c] if c < len(r) else "" for r in rows]


def _agreement(xs, ys):
    """두 열이 같은 정도 — 우연히 같을 몫을 뺀 비율(Cohen's kappa). 둘 다 늘 같은 값이면 근거가 없어 None."""
    n, cx, cy = len(xs), Counter(xs), Counter(ys)
    chance = sum(k * cy.get(v, 0) for v, k in cx.items()) / (n * n)
    if chance > 1 - 1e-9:
        return None
    return (sum(1 for x, y in zip(xs, ys) if x == y) / n - chance) / (1 - chance)


def _joined_rows(a_rows, b_rows, pairs, limit):
    """pairs(열 짝) 가운데 값이 가장 고유한 열로 맞춘 (A 행들, B 행들) — limit 행까지. 두 행도 못 맞추면 None."""
    want = 0.9 * min(len(a_rows), len(b_rows))
    best: list = []

    def join(av, bv):
        """양쪽에 한 번씩만 있는 값으로 맞춘 행 짝."""
        ca, cb = Counter(av), Counter(bv)
        at = {v: i for i, v in enumerate(av) if ca[v] == 1}
        return [(at[v], j) for j, v in enumerate(bv) if cb[v] == 1 and v in at and any(v)]
    for a, b in pairs[:12]:
        got = join(_column(a_rows, a), _column(b_rows, b))
        if len(got) > len(best):
            best = got
        if len(best) >= want:
            break
    if len(best) < want and len(pairs) > 1:   # 고유한 열이 없다 — 짝지은 열을 묶어 맞춘다
        got = join(list(zip(*(_column(a_rows, a) for a, _b in pairs))),
                   list(zip(*(_column(b_rows, b) for _a, b in pairs))))
        if len(got) > len(best):
            best = got
    if len(best) < 2:
        return None
    best = best[::len(best) // limit + 1]
    return [a_rows[i] for i, _j in best], [b_rows[j] for _i, j in best]


def _names_contradicted(a_data, b_data, kr, pairs, placed=False) -> bool:
    """3파일용 — 이름으로 맞춘 열의 값은 서로 다른데 **다른 열과는 뚜렷이 같은가**.

    머리글 행이 없는 파일에서 첫 행에 같은 값이 여럿이면(1,0,0,5) 열 하나를 끼우거나 지웠을 때 'n번째 같은
    이름' 이 옆 열로 밀려, 다른 열의 값이 충돌 없이 자동 병합됐다. 열 수가 달라 위치로도 맞출 수 없으므로
    사람이 보게 한다. placed: 이름이 아니라 자리로 맞춘 짝(columns_may_shift)이라 밀린 열이 없어도 본다."""
    if not placed and all(a == b for a, b in pairs):
        return False                         # 밀린 열이 없다
    both = [(a, b) for a, b in pairs if a is not None and b is not None]
    joined = _joined_rows(a_data[kr + 1:], b_data[kr + 1:], sorted(both, key=lambda t: t[0] != t[1]), 300)
    if joined is None:
        return False
    ra, rb = joined
    a_cols = [_column(ra, c) for c in range(sum(1 for a, _b in pairs if a is not None))]
    b_cols = [_column(rb, c) for c in range(sum(1 for _a, b in pairs if b is not None))]
    left = 4000                              # 견주는 횟수 상한 — 열이 아주 많은 시트
    for a, b in both:
        own = _agreement(a_cols[a], b_cols[b])
        if own is None or own >= 0.3:
            continue
        for xs, others, skip in ((a_cols[a], b_cols, b), (b_cols[b], a_cols, a)):
            for c, ys in enumerate(others):
                if c == skip:
                    continue
                left -= 1
                if left < 0:
                    return False
                if (_agreement(xs, ys) or 0) > max(0.5, own + 0.4):
                    return True
    return False


def _last_value_col(data: list, start: int) -> int:
    """start 열부터 오른쪽에서 값이 있는 마지막 열 번호. 없으면 start - 1.

    행 길이가 아니라 **값**으로 본다 — 읽기가 빈 칸으로 행을 채워 두어도 값 없는 꼬리는
    열이 아니다. 행마다 오른쪽 끝에서 지금까지 찾은 자리까지만 훑고, 가장 넓은 행의 끝까지 찾았으면 멈춘다
    (열기 한 번에 스무 번 가까이 불려, 20만 행 세 파일에서 0.4초가 걸렸다)."""
    best = start - 1
    end = max(map(len, data), default=0) - 1
    for row in data:
        if best >= end:
            break
        for c in range(len(row) - 1, best, -1):
            v = row[c]
            if v is not None and v != "":
                best = c
                break
    return best


def usable_col_meta(col_meta: list | None, key_col: int | tuple) -> list | None:
    """그 col_meta 를 실제로 쓸 수 있나 — 못 쓰면 None(= 위치 기준).

    키 열이 **양쪽 파일에 다 있어야** 행을 맞출 수 있다. 한쪽에만 있으면 그쪽 파일의 모든
    행이 빈 키로 탈락해 비교에서 통째로 사라진다. 키 열이 여럿이면 하나라도 한쪽에만 있을 때 쓰지 않는다 —
    남은 열만으로 맞추면 고르지 않은 키로 비교한 것이 된다.

    판정을 여기 한 군데로 모은 이유: compute_diff 가 속으로 물러서 버리면, 화면은 맞춘
    col_meta 로 그리는데 매트릭스는 위치 기준으로 만들어진 상태가 된다 — 열이 어긋난 채
    보이고, 그 좌표로 저장까지 간다. 부르는 쪽과 계산하는 쪽이 같은 규칙을 봐야 한다.
    """
    if not col_meta:
        return None
    keys = key_cols(key_col)
    if not keys:                            # ROW 순서 — 헤더 개념이 없다
        return None
    return col_meta if all(c < len(col_meta) and None not in col_meta[c] for c in keys) else None


def file_keys(col_meta: list | None, key_col, n: int = 2) -> tuple:
    """화면 키 열 → 파일마다의 키 열 n 개(하나면 정수, 여럿이면 key_col 과 같은 순서의 튜플).
    col_meta 는 usable_col_meta 를 거친 것 — 없으면 화면 열이 곧 파일 열이다."""
    key_col = one_key(key_col)
    if not col_meta:
        return (key_col,) * n
    if isinstance(key_col, int):
        return tuple(col_meta[key_col])
    return tuple(zip(*(col_meta[c] for c in key_col)))


def _cell_status(a_val: str, b_val: str) -> str:
    """added: 한쪽 파일에만 값이 있음 (A 전용/B 전용 모두) / modified: 양쪽 값이 다름."""
    if (a_val == "") != (b_val == ""):
        return STATUS_ADDED
    if a_val != b_val:
        return STATUS_MODIFIED
    return STATUS_SAME


def row_order(*datas) -> list:
    """행 순서 비교의 행 짝 [(파일마다 원본 행 번호 | None)]. JSON 의 표 밖 항목은 레코드 수가 다르면 상대의
    레코드와 같은 자리에 오므로, 레코드 아래에서 경로끼리 맞춘다."""
    ends = [len(d) - getattr(d, "extra_rows", 0) for d in datas]
    out = [tuple(i if i < n else None for n in ends) for i in range(max(ends))]
    paths: dict = {}
    for f, (d, n) in enumerate(zip(datas, ends)):
        for i in range(n, len(d)):
            paths.setdefault(match_key(d[i][d.path_col]), [None] * len(datas))[f] = i
    return out + [tuple(p) for p in paths.values()]


def _compute_diff_row_order(
    a_data: list[list], b_data: list[list],
) -> tuple[list[list], list[tuple[int | None, int | None]]]:
    """키 없음 — 행 순서 그대로 1:1 매칭."""
    cols = max(
        (max(len(r) for r in a_data) if a_data else 0),
        (max(len(r) for r in b_data) if b_data else 0),
    )
    diff_matrix: list[list] = []
    row_meta = row_order(a_data, b_data)
    for a_idx, b_idx in row_meta:
        a_row = a_data[a_idx] if a_idx is not None else []
        b_row = b_data[b_idx] if b_idx is not None else []
        row = []
        for c in range(cols):
            av = a_row[c] if c < len(a_row) else ""
            bv = b_row[c] if c < len(b_row) else ""
            row.append((_cell_status(av, bv), av, bv))
        diff_matrix.append(row)
    return diff_matrix, row_meta


def compute_diff(
    a_data: list[list], b_data: list[list], key_col: int | tuple = 0, key_row: int = 0,
    col_meta: list | None = None, by_content: set | None = None,
) -> tuple[list[list], list[tuple[int | None, int | None]]]:
    """
    key_col 열 값을 키로 행을 매칭하여 diff를 계산한다.
    key_col == -1 이면 행 순서 기반(ROW order) 비교를 수행한다(key_row 무시).
    key_col 이 열 튜플이면 **그 열들의 값이 모두 같은** 행끼리 맞춘다(묶은 키 — join_key). 열을 적은 순서는 결과에
    영향을 주지 않는다. 모든 키 칸이 빈 행만 빈 키이고, 일부만 빈 행은 그대로 키다. 위 행의 값으로 채우지 않는다.

    col_meta: match_columns() 가 만든 [(a_col, b_col), ...] — 화면 열 ↔ 파일 열.
    None 이면 항등 매핑(화면 열 = 양쪽 파일의 같은 열 번호) = 예전 그대로의 동작이다.
    key_col 은 **화면 열** 번호이며, 항등 매핑에서는 파일 열 번호와 같다.
    키 열이(여럿이면 모두) 양쪽 파일에 다 있지 않으면 행을 맞출 수 없으므로 항등 매핑으로 물러선다.

    key_row: 헤더 행 인덱스(기본 0). 행 0..key_row(프리앰블 + 헤더)는 키 매칭 없이
    위치 기준 1:1로 상단에 그대로 방출하고, 행 key_row+1 이후만 key_col 값으로 매칭한다.
    key_row 가 데이터 범위를 벗어나면 본문 없이 전 행이 1:1이 된다(안전 처리).

    키가 비었거나 겹치는 행도 빼지 않는다 — 그런 행이 하나라도 있으면 3파일과 같은 방식으로 **내용에 따라**
    짝짓는다(diff3_engine.pair_rows2). 값이 하나도 없는 행만 뺀다. by_content 에 집합을 주면 그렇게 짝지은
    화면 행 번호를 채운다 — 키로는 가리킬 수 없는 행이다.

    행 순서: A 의 순서를 뼈대로 하고, B 에만 있는 키(신규 행)는 B 에서의 자리에 끼운다
    (자세한 규칙은 아래 본문 주석 참고). B 끝에 추가된 신규 행만 표 맨 아래로 간다.

    반환값:
      diff_matrix : list of rows, 각 row = [(status, a_val, b_val), ...]
      row_meta    : [(orig_a_row, orig_b_row), ...]  — None 은 해당 파일에 없는 행.
                    값은 항상 원본 파일 기준 0-based 행 번호(병합 저장 좌표와 일치).
    """
    if not a_data and not b_data:
        return [], []
    key_col = one_key(key_col)
    if key_col == -1:
        return _compute_diff_row_order(a_data, b_data)

    kr = key_row if (key_row and key_row > 0) else 0
    n_head = kr + 1   # 프리앰블+헤더 행 수 (행 0..kr)

    wide = max(
        (max(len(r) for r in a_data) if a_data else 0),
        (max(len(r) for r in b_data) if b_data else 0),
    )
    col_meta = usable_col_meta(col_meta, key_col)
    a_key, b_key = file_keys(col_meta, key_col)
    if not col_meta:
        col_meta = [(c, c) for c in range(wide)]
    cols = len(col_meta)

    def make_row(a_row, b_row):
        row = []
        for ac, bc in col_meta:
            av = a_row[ac] if (ac is not None and ac < len(a_row)) else ""
            bv = b_row[bc] if (bc is not None and bc < len(b_row)) else ""
            row.append((_cell_status(av, bv), av, bv))
        return row

    # 본문(헤더 다음 행부터)만 키 인덱싱. 원본 행 번호 그대로.
    a_body = body_keys(a_data, a_key, n_head)
    b_body = body_keys(b_data, b_key, n_head)
    split = split_case_keys((k for _i, _r, k in a_body), (k for _i, _r, k in b_body))
    a_keys = [row_key(k, split) for _i, _r, k in a_body]
    b_keys = [row_key(k, split) for _i, _r, k in b_body]
    a_map: dict = {k: (i, row) for k, (i, row, _raw) in zip(a_keys, a_body)}
    b_map: dict = {k: (i, row) for k, (i, row, _raw) in zip(b_keys, b_body)}
    unique = (len(a_map) == len(a_keys) and len(b_map) == len(b_keys)
              and "" not in a_map and "" not in b_map)

    # 표시 순서: A 의 순서가 뼈대. B 에만 있는 키(= 신규 행)는 **B 에서의 제자리**에 끼운다.
    #
    # 끼우는 자리는 'B 에서 그 행 다음에 나오는, 양쪽에 다 있는 키' 바로 앞이다(고전적
    # diff 정렬과 같은 규칙). 그래서 B 중간에 새로 넣은 행이 표에서도 그 이웃 사이에 보이고,
    # 예전처럼 맨 아래로 밀려 원래 위치를 잃지 않는다.
    #  · A 에만 있는 행(삭제)과 자리가 겹치면 삭제 → 신규 순서로 놓인다.
    #  · B 끝에 붙은 신규 행은 뒤에 공통 키가 없으므로 예전과 같이 표 맨 아래로 간다.
    #  · 공통 키의 순서가 A/B 에서 다르면 A 순서를 따른다(뼈대가 A 이므로).
    if unique:
        inserts: dict[str, list[str]] = {}   # 공통 키 → 그 앞에 끼워 넣을 B 전용 키들
        pending: list[str] = []
        for k in b_keys:
            if k in a_map:
                if pending:
                    inserts.setdefault(k, []).extend(pending)
                    pending = []
            else:
                pending.append(k)

        all_keys: list = []
        for k in a_keys:
            all_keys.extend(inserts.get(k, ()))
            all_keys.append(k)
        all_keys.extend(pending)   # 뒤에 공통 키가 없는 신규 행 = B 의 맨 끝에 추가된 행
    else:
        from .diff3_engine import pair_rows2
        a_map, b_map, all_keys = pair_rows2(a_data, b_data, col_meta, key_col, kr)

    diff_matrix: list[list] = []
    row_meta: list[tuple] = []

    # 프리앰블 + 헤더 행: 위치 기준 1:1 (행 0..kr). 한쪽에만 있는 행은 그쪽만.
    head_n = min(n_head, max(len(a_data), len(b_data)))
    for i in range(head_n):
        a_present = i < len(a_data)
        b_present = i < len(b_data)
        diff_matrix.append(make_row(a_data[i] if a_present else [],
                                    b_data[i] if b_present else []))
        row_meta.append((i if a_present else None, i if b_present else None))

    # 본문 행
    for key in all_keys:
        a_idx, a_row = a_map[key] if key in a_map else (None, [])
        b_idx, b_row = b_map[key] if key in b_map else (None, [])
        if by_content is not None and not unique and (
                isinstance(key, tuple) or key.startswith("\x00")):
            by_content.add(len(diff_matrix))
        diff_matrix.append(make_row(a_row, b_row))
        row_meta.append((a_idx, b_idx))

    return diff_matrix, row_meta
