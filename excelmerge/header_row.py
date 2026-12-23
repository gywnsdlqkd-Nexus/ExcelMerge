"""제목 줄 아래에 있는 머리글 행을 찾는다 — 기억하거나 사용자가 고른 키가 없는 시트에서만 쓴다. Qt 에 의존하지 않는다.

키 행의 기본값은 1행이다. 표 위에 제목 · 작성일 · 빈 줄이 있으면 제목이 열 이름 노릇을 해서 열이 위치로 짝지어졌고,
한쪽이 열 하나만 끼워도 그 오른쪽 값이 다른 머리글 아래에 저장됐다. 2파일과 3파일이 같은 판정을 쓴다.

낱말이나 언어가 아니라 **모양**으로만 정하고, 조금이라도 애매하면 0(1행 — 예전 그대로)이다.
"""
import re

from .diff3_engine import match_columns3, usable_col_meta3
from .diff_engine import (_agreement, _column, _joined_rows, _last_value_col, match_columns, name_text, usable_col_meta)

_SCAN_ROWS = 20             # 머리글을 찾는 앞쪽 행 수
_BODY_ROWS = 200            # 머리글 아래에서 살펴보는 행 수
_MAX_NOTES = 6              # 머리글 위에 있을 수 있는 여러 칸짜리 줄(작성자 · 부서) 수
_MAX_NAME = 60              # 이보다 긴 글은 열 이름이 아니라 설명으로 본다
_DATE_RE = re.compile(r"\d{1,4}([-/.])\d{1,2}(\1\d{1,4})?(?:[ T]\d.*)?|\d{1,2}:\d\d(:\d\d)?.*")


def _kind(text: str) -> str:
    """칸의 모양 — 't' 글자, 'n' 숫자 · 날짜 · 참거짓, 's' 기호뿐('#' · '-')."""
    if text in ("true", "false", "TRUE", "FALSE"):
        return "n"
    if any(ch.isdigit() for ch in text):
        if not any(ch.isalpha() for ch in text):
            return "n"
        try:
            float(text)                       # 1E-05
            return "n"
        except ValueError:
            return "t"
    return "t" if any(ch.isalpha() for ch in text) else "s"


def _cells(row) -> dict:
    """{열: 글자} — 빈 칸과 오류 칸은 뺀다."""
    out = {}
    for c, v in enumerate(row):
        if v:
            t = name_text(v)
            if t:
                out[c] = t
    return out


def _is_years(texts) -> bool:
    return all(t.isdecimal() and 1900 <= int(t) < 2200 for t in texts)


def _is_series(texts) -> bool:
    """연도 · 월 · 날짜처럼 차례로 이어지는 머리글인가 — 정수는 같은 간격, 날짜는 한 방향."""
    if len(texts) < 2:
        return False
    if all(t.isdecimal() for t in texts):
        nums = [int(t) for t in texts]
        if _is_years(texts) and nums in (sorted(set(nums)), sorted(set(nums), reverse=True)):
            return True                       # 연도 — 중간 해가 빠질 수 있다
        steps = {b - a for a, b in zip(nums, nums[1:])}
        # 두 수는 언제나 '같은 간격' 이라 1 차이만 센다 — 첫 데이터 행의 번호와 수량일 수 있다
        return len(steps) == 1 and 0 not in steps and (len(nums) > 2 or steps <= {1, -1})
    if all(_DATE_RE.fullmatch(t) for t in texts):
        width = max(map(len, texts))
        keys = [t.zfill(width) for t in texts]
        return all(a < b for a, b in zip(keys, keys[1:])) or all(a > b for a, b in zip(keys, keys[1:]))
    return False


class _Sheet:
    """한 파일의 앞부분 — 행마다 채운 칸을 한 번만 모은다."""

    def __init__(self, data):
        self.data = data
        self._rows: dict = {}

    def row(self, r: int) -> dict:
        got = self._rows.get(r)
        if got is None:
            got = self._rows[r] = _cells(self.data[r])
        return got

    def body(self, h: int) -> list:
        end = min(len(self.data), h + 1 + _BODY_ROWS)
        return [cells for cells in (self.row(r) for r in range(h + 1, end)) if cells]

    def names(self, h: int) -> dict:
        """h 행의 열 이름 — 빈 칸 아래로 이어지는 병합(위 줄에만 이름이 있는 열)은 위 줄의 이름을 쓴다."""
        return {**({c: t for c, t in self.row(h - 1).items()} if len(self.row(h - 1)) > 1 else {}),
                **self.row(h)} if h else self.row(h)

    def first_col(self, h: int) -> int:
        """표의 첫 열 — 이름이 있거나, 이름이 비었어도 본문이 절반 넘게 찬 첫 열(교차표의 모서리 칸)."""
        names, body = self.names(h), self.body(h)
        for c in range(max(names, default=0) + 1):
            if c in names or 2 * sum(1 for cells in body if c in cells) > len(body):
                return c
        return 0

    def check(self, h: int):
        """h 행이 이 파일의 머리글로 보이나 → None(아니다) 또는 (뚜렷한가, 표 본문 행 수, 뚜렷해야만 쓰는가).
        뚜렷함 = 글자 이름 아래가 숫자 · 날짜이거나, 이름이 연도처럼 이어진다."""
        head = self.row(h)
        kinds = {c: _kind(t) for c, t in head.items()}
        texts = [t for c, t in head.items() if kinds[c] == "t"]
        numbers = [t for c, t in head.items() if kinds[c] == "n"]
        series = _is_series(numbers)
        if (len(head) < 2 or any(len(t) > _MAX_NAME for t in texts) or (numbers and not series)
                or len(set(texts)) < (1 if len(numbers) > 2 or (numbers and _is_years(numbers)) else 2)
                or 2 * len({t.casefold() for t in head.values()}) < len(head)):
            return None
        above = [self.row(r) for r in range(h)]
        notes = [cells for cells in above if len(cells) > 1]
        if len(notes) > _MAX_NOTES:
            return None                       # 위에 이미 다른 표가 있다
        named = self.names(h)
        # 위 행은 제목 모양이어야 한다. 바로 윗줄은 두 줄 머리글의 묶음 이름('2024' 두 칸 병합)일 수 있는데, 그러면
        # 더 위에 제목이 있을 때만 받아들인다 — 1행부터 머리글인 표는 건드리지 않는다.
        # 제목 아래 몇 줄뿐인 작성 정보(short)는 칸이 많아도 빈 줄로 떨어져 있으면 제목으로 본다. 여러 칸짜리 줄이
        # 빈 줄 없이 바로 이어지면 그 줄이 (옆에 다른 표가 붙은) 진짜 머리글일 수 있어 정하지 않는다.
        joined, short = True, len(self.row(0)) < 2 and len(notes) <= 3
        for r in range(h - 1, -1, -1):
            cells = above[r]
            if len(cells) > 1:
                group = r == h - 1 and self._is_group(cells, head)
                if r == h - 1 == 0 or not (group or (not joined and (short or 2 * len(cells) <= len(named)))):
                    return None
            elif not cells:
                joined = False
        if any(min(len(x), len(y)) > 2 and min(len(x), len(y)) >= len(named) for x, y in zip(above, above[1:])):
            return None                       # 이 행만큼 넓은 줄이 위에 이어진다 — 제목이 아니라 다른 표다
        body = self.body(h)
        if not body:
            return False, 0, False
        below = self.row(h + 1)
        if 2 * len(below) >= 3 * len(head) and all(_kind(t) == "t" for t in below.values()):
            return None                       # 바로 아래가 칸을 더 채운 글자 행 — 이 행은 표의 제목이다
        dense = [cells for cells in body if 2 * len(cells) >= len(head)]
        near = body[:30]
        first = self.first_col(h)
        if 5 * sum(1 for cells in near if min(cells) < first) > len(near):
            return None                       # 왼쪽에 다른 내용이 있다 — 옆에 붙은 작은 표의 머리글이다
        filled = [c for c in {c for cells in near for c in cells}
                  if 2 * sum(1 for cells in near if c in cells) >= len(near)]
        if not dense or not filled or 5 * sum(1 for c in filled if c in named) < 4 * len(filled):
            return None
        # 자기 열의 값으로 되풀이되면 머리글이 아니라 데이터다(같은 머리글이 통째로 다시 나오는 것은 뺀다)
        others = [cells for cells in body if cells != head]
        repeated = sum(1 for c, t in head.items() if any(cells.get(c) == t for cells in others))
        # 숫자는 이 행에 바로 이어진 줄에서 본다 — 제목과 표 사이의 두 칸짜리 범례는 아래 표의 숫자와 상관없다
        block = []
        for r in range(h + 1, min(len(self.data), h + 1 + _BODY_ROWS)):
            if not self.row(r):
                break
            if 2 * len(self.row(r)) >= len(head):
                block.append(self.row(r))
        contrast = False
        for c in head:
            values = [cells[c] for cells in block or dense if c in cells] if kinds[c] == "t" else ()
            if values and 5 * sum(1 for v in values if _kind(v) == "n") >= 4 * len(values):
                contrast = True
                break
        if numbers:
            cols = [c for c in head if kinds[c] == "n"]
            contrast = 2 * sum(1 for cells in near if _is_series([cells.get(c, "") for c in cols])) < len(near)
            if not contrast:
                return None
        if contrast:
            if 4 * repeated > len(head) or len(notes) > len(dense) + 1:
                return None
            return True, len(dense), False
        if repeated:
            return None
        return False, len(dense), bool(notes) or len(dense) < 2

    @staticmethod
    def _is_group(upper: dict, head: dict) -> bool:
        """upper 가 head 의 묶음 줄인가 — 묶음 이름 오른쪽이 비어 있고 그 아래에는 이름이 있다. 칸마다 바로 아래에 값이 하나씩
        있는 줄이 더 많으면 묶음이 아니라 진짜 머리글과 첫 행이다."""
        spans = {c for c in upper if c + 1 not in upper and c + 1 in head}
        single = sum(1 for c in upper if c in head and c not in spans)
        return (len(upper) < len(head) + sum(1 for c in upper if c not in head)
                and len(spans) >= max(1, single))


def find_header_row(*datas) -> int:
    """모든 파일에서 같은 자리에 있는 머리글 행 번호(0부터). 1행이거나 확실하지 않으면 0.

    조건: 위 행은 모두 제목 모양(한 칸 이하, 여러 칸이면 표 폭의 절반 이하)이고, 그 아래 첫 표 모양 행이 서로 다른
    글자 이름이며 파일끼리 이름이 같다. 위에 여러 칸짜리 줄이 있으면 아래 열이 숫자인 것처럼 머리글임이 뚜렷해야 한다."""
    if len(datas) < 2 or any(len(d) < 2 for d in datas):
        return 0
    sheets = [_Sheet(d) for d in datas]
    end = min(_SCAN_ROWS, *(len(d) for d in datas))
    first = [len(s.row(0)) for s in sheets]
    for h in range(1, end):
        if any(len(s.row(h)) < 2 for s in sheets):
            continue
        # 1행이 이미 표 폭만큼 차 있으면 여기서 끝난다(대부분의 파일)
        if any(n > 1 and 2 * n > len(s.names(h)) for n, s in zip(first, sheets)):
            continue
        found = [s.check(h) for s in sheets]
        if None in found or not any(n for _sure, n, _need in found):
            continue
        sure = any(ok for ok, _n, _need in found)
        sets = [set(s.row(h).values()) for s in sheets]
        common, small = set.intersection(*sets), min(map(len, sets))
        # 뚜렷하지 않거나 본문이 짧으면 이름이 모두 같아야 한다(열을 더한 것만 다름)
        if len(common) < 2 or 2 * len(common) < small or (
                len(common) < small and not (sure and max(n for _s, n, _need in found) >= 3)):
            continue
        if not sure and (max(map(len, sets)) < 3 or any(need for _s, _n, need in found)):
            continue
        return h
    return 0


def _own_header(data) -> int | None:
    """이 파일만 보고 찾은 머리글 행 번호(0부터). 확실하지 않으면 None."""
    sheet = _Sheet(data)
    for h in range(min(_SCAN_ROWS, len(data))):
        head = sheet.row(h)
        got = sheet.check(h) if len(head) > 1 else None
        if got and got[1] and (got[0] or (len(head) > 2 and not got[2])):
            return h
        if len(head) > 1 and h == 0:
            return None                       # 1행이 제목도 머리글도 아니다
    return None


def _pairs_by_own_headers(a_data, b_data):
    """머리글이 파일마다 **다른 행**에 있을 때(제목 줄 수가 다름)의 열 짝 — 한쪽 이름이 다른 쪽에 모두 있을 때만.
    키 행은 하나뿐이라 옮기지 못하지만, 열은 이름으로 맞춰야 값이 다른 머리글 아래로 가지 않는다."""
    if len(_cells(a_data[0])) > 1 and len(_cells(b_data[0])) > 1:
        return None                           # 둘 다 1행부터 표다(대부분의 파일)
    a, b = _own_header(a_data), _own_header(b_data)
    if a is None or b is None or a == b:
        return None
    small, large = sorted((set(_cells(d[h]).values()) for d, h in ((a_data, a), (b_data, b))), key=len)
    if len(small) < 2 or not small <= large:
        return None
    a_data, b_data = a_data[a:], b_data[b:]
    pairs = match_columns(a_data, b_data, 0)
    if pairs and _one_sided(pairs):
        return None                           # 같은 이름이 여럿이라 옆 열로 밀렸을 수 있다
    c = _key_pair(pairs, (_Sheet(a_data).first_col(0), _Sheet(b_data).first_col(0))) if pairs else None
    return (c, pairs) if c is not None and any(a != b for a, b in pairs) else None


def _key_pair(pairs, firsts):
    """화면 열 짝에서 키로 쓸 열 — 파일마다의 첫 열끼리 짝이면 그 열, 한 파일만 앞에 열을 끼웠으면 나머지 파일의
    첫 열. 첫 열이 모두 자기 파일에만 있으면 키 열의 이름이 바뀐 것이라 None(키 열을 짐작하지 않는다)."""
    for i, first in enumerate(firsts):
        c = next((c for c, t in enumerate(pairs) if t[i] == first), None)
        if c is not None and None not in pairs[c]:
            return c
    return None


def _one_sided(pairs) -> bool:
    """짝 없는 열이 양쪽에 다 있나 — 머리글 이름을 바꾼 열이면 이름 짝이 한 열을 둘로 가른 것이다."""
    return any(b is None for _a, b in pairs) and any(a is None for a, _b in pairs)


def _same_places(a_data, b_data, h: int, pairs):
    """이름만 바뀐 열이 있을 때 — 짝 없는 열끼리 같은 자리이고 값도 절반 넘게 같으면 자리로 맞춘 열 짝, 아니면 None."""
    if any(a != b for a, b in pairs if a is not None and b is not None):
        return None
    wa, wb = (_last_value_col(d, 0) + 1 for d in (a_data, b_data))
    n = min(wa, wb)
    only_a, only_b = {a for a, b in pairs if b is None and a < n}, {b for a, b in pairs if a is None and b < n}
    joined = _joined_rows(a_data[h + 1:], b_data[h + 1:], [(c, c) for c in range(n)], 300)
    if joined is None or not only_a or only_a != only_b:
        return None
    for c in only_a:
        xs, ys = (_column(rows, c) for rows in joined)
        if 2 * sum(1 for x, y in zip(xs, ys) if x == y) < len(xs):
            return None
    return _places(a_data, b_data)


def _moved(pairs) -> bool:
    """이름 짝이 자리와 다른 열이 있나 — 없으면 키 행이 1행이어도 열은 같은 자리끼리 맞는다."""
    return any(a != b for a, b in pairs or () if a is not None and b is not None)


def _above_shifted(a_data, b_data, h: int) -> bool:
    """머리글 위의 같은 줄이 두 파일에서 다른 자리에 있나 — 키 행 위는 자리끼리 견주므로, 제목이 아니라 행이 끼거나
    빠지는 목록이면 1행을 키 행으로 두어 행을 맞추는 편이 낫다. 줄은 첫 값으로 가린다."""
    ups = [[next(iter(_cells(d[r]).items()), None) for r in range(h)] for d in (a_data, b_data)]
    return any(x and x != y and x in ups[1] for x, y in zip(*ups))


def _moved_namesakes(a_data, b_data, h: int, pairs) -> list:
    """같은 이름이 여럿인 열 가운데 다른 자리와 짝지은 것 — 'n번째 같은 이름' 이라 옆 열로 밀렸을 수 있다."""
    names = [[name_text(v) for v in d[h]] for d in (a_data, b_data)]
    return [t for t in pairs if None not in t and t[0] != t[1]
            and any(c < len(n) and n.count(n[c]) > 1 for c, n in zip(t, names))]


def _namesakes_differ(base, side, h: int, pairs) -> bool:
    """3파일용 — 자리를 옮겨 짝지은 같은 이름의 열이 값으로는 같은 열로 보이지 않나. 자동 병합이 다른 열에 쓰게 된다."""
    moved = _moved_namesakes(base, side, h, pairs)
    if not moved:
        return False
    joined = _joined_rows(base[h + 1:], side[h + 1:], [t for t in pairs if None not in t and t not in moved] or moved, 300)
    if joined is None:
        return True
    fits = [_agreement(*(_column(rows, c) for rows, c in zip(joined, t))) for t in moved]
    return any(f is not None and f < 0.5 for f in fits)


def _placed_better(a_data, b_data, h: int, pairs) -> bool:
    """같은 이름이 여럿이라 'n번째 같은 이름' 짝이 옆 열로 밀렸나 — 그런 열이 있고, 맞춘 행의 다른 칸 수가 자리끼리일
    때 더 적으면 참이다(열 하나의 이름만 바꾼 두 줄 머리글)."""
    if not _moved_namesakes(a_data, b_data, h, pairs):
        return False
    joined = _joined_rows(a_data[h + 1:], b_data[h + 1:], [t for t in pairs if t[0] == t[1]] or [(0, 0)], 300)
    if joined is None:
        return _one_sided(pairs)              # 확인할 행이 없다 — 이름이 바뀐 열이 섞였을 수 있으면 예전 그대로
    empty = [""] * len(joined[0])

    def cost(cols):
        xs, ys = ([empty if c is None else _column(rows, c) for c in side] for rows, side in zip(joined, zip(*cols)))
        return sum(1 for x, y in zip(xs, ys) for p, q in zip(x, y) if p != q)
    return cost(_places(a_data, b_data)) < cost(pairs)


def _places(a_data, b_data) -> list:
    """자리끼리 맞춘 열 짝."""
    wa, wb = (_last_value_col(d, 0) + 1 for d in (a_data, b_data))
    return [(c if c < wa else None, c if c < wb else None) for c in range(max(wa, wb))]


def auto_key(a_data, b_data):
    """2파일 — 저절로 정한 (키 행, 화면 키 열, 열 짝). 머리글을 찾지 못했으면 1행 · 첫 열."""
    h = find_header_row(a_data, b_data) if a_data and b_data else 0
    if h:
        pairs = match_columns(a_data, b_data, h)
        if pairs and _one_sided(pairs):
            pairs = _same_places(a_data, b_data, h, pairs) or pairs
        if pairs and _placed_better(a_data, b_data, h, pairs):
            pairs = _places(a_data, b_data)
        firsts = _Sheet(a_data).first_col(h), _Sheet(b_data).first_col(h)
        if pairs:
            c = _key_pair(pairs, firsts)
        else:
            c = firsts[0] if firsts[0] == firsts[1] else None
        if (c is not None and (not pairs or usable_col_meta(pairs, c))
                and (_moved(pairs) or not _above_shifted(a_data, b_data, h))):
            return h, c, pairs
    elif len(a_data) > 1 and len(b_data) > 1:
        found = _pairs_by_own_headers(a_data, b_data)
        if found:
            return 0, *found
    return 0, 0, match_columns(a_data, b_data, 0)


def auto_key3(left, base, right):
    """3파일 — 저절로 정한 (키 행, 가운데 파일의 키 열). 이 시트가 없는 파일은 빼고 본다."""
    here = [d for d in (left, base, right) if d]
    h = find_header_row(*here) if base else 0
    if not h:
        return 0, 0
    first = _Sheet(base).first_col(h)
    pairs = match_columns3(left, base, right, h) if len(here) == 3 else None
    if (not any(_moved([(t[1], t[i]) for t in pairs or ()]) for i in (0, 2))
            and any(_above_shifted(base, d, h) for d in here)):
        return 0, 0
    if len(here) == 3:
        if pairs:
            for i, d in ((0, left), (2, right)):
                two = [(t[1], t[i]) for t in pairs if (t[1], t[i]) != (None, None)]
                # 이름이 바뀐 열이거나 같은 이름끼리 밀린 열일 수 있다 — 예전 그대로 위치로 맞추고 자동 병합을 막는다
                if _one_sided(two) or _namesakes_differ(base, d, h, two):
                    return 0, 0
            c = _key_pair([(b, l, r) for l, b, r in pairs],
                          [_Sheet(d).first_col(h) for d in (base, left, right)])
            return (h, pairs[c][1]) if c is not None and usable_col_meta3(pairs, c) else (0, 0)
    # 이 행으로도 이름으로 맞추지 못한다 — 머리글이 다르면 옮겨도 자동 병합만 막히므로 예전 그대로 둔다
    same = all(_Sheet(d).first_col(h) == first and _cells(d[h]) == _cells(base[h]) for d in here)
    return (h, first) if same else (0, 0)
