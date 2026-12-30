# -*- coding: utf-8 -*-
"""수식의 참조를 다른 파일의 같은 행 · 같은 열로 옮긴다 — '수식 포함' 병합의 계산 부분(Qt · 파일 접근 없음).

거리로 옮기지 않는다(복사 · 붙여넣기 방식이 아니다). 비교 화면이 짝지은 행 · 열을 따라가므로, 옮긴 수식을 Excel 이
다시 계산한 결과는 참조하는 값이 같은 한 화면에서 병합한 값과 같다. 옮길 수 없으면 Refuse(이유)를 낸다 — 그 셀은
계산된 값으로 저장한다.

· scan    : 수식 글자 → 조각(참조 · 함수 · 이름 · 표 · 글자).
· LineMap : 행(또는 열) 하나와 범위의 짝.
· Pair    : 시트 하나의 짝 — 행 · 열 · 두 파일의 값.
· Mover   : 한 시트의 수식을 옮긴다.

번호는 모두 Excel 처럼 1부터 세고, 받는 쪽 번호는 **저장이 끝난 파일**의 번호다(행 삭제로 당기고 새 행이 붙은 뒤).
"""
import bisect
import functools
import re
from collections import Counter, namedtuple

from .colref import column_index_from_string, get_column_letter
from .ooxml import NAME_FIRST, NAME_REST
from .row_shift import MAX_ROW, _bracket_end, _col_name

MAX_COL = 16384
MAX_FORMULA = 8192                       # 저장하는 글자 수의 한도 — 넘으면 Excel 이 파일을 열지 못한다

# 옮기지 못한 이유(merge_notes.FORMULA_REASONS 가 문구를 정한다)
ROW, COL, RANGE, SHEET, OTHER, NAME, FUNCTION, TABLE, BOOK, KIND, PLACE, CYCLE, DATE, LIMIT, PAIR = (
    "row", "col", "range", "sheet", "other", "name", "function", "table", "book", "kind", "place", "cycle", "date",
    "limit", "pair")


class Refuse(Exception):
    """이 수식은 옮길 수 없다 — args[0] = 이유."""


# ── 조각 ─────────────────────────────────────────────────────────────────────

# kind = "text" 그대로 쓰는 글자 | "string" 글자 상수 | "number" | "open" · "close" 괄호 | "func" 함수(괄호 포함)
#      | "ref" 셀 · 행 · 열 참조 | "name" 이름 정의 | "table" 표 참조 | "bad" 옮길 수 없는 것(text = 이유)
# book = 시트 접두의 외부 통합문서 번호, sheet = 접두의 시트 이름(없으면 None), ends = [(열$, 열, 행$, 행)] 한두 개
Token = namedtuple("Token", "kind text book sheet ends", defaults=(None, None, None))

_CELL = r"\$?[A-Za-z]{1,3}\$?\d+"
_PREFIX = rf"(?:'(?:[^']|'')*'|(?:\[\d+\])?{NAME_FIRST}{NAME_REST}*(?::{NAME_FIRST}{NAME_REST}*)?)!"
_TOKEN = re.compile(
    r'(?P<string>"(?:[^"]|"")*")'
    r"|(?P<error>\#(?:N/A|DIV/0!|[A-Z_]+[!?]?))"
    rf"|(?P<prefix>{_PREFIX})?"
    rf"(?P<area>{_CELL}:{_CELL}|{_CELL}|\$?[A-Za-z]{{1,3}}:\$?[A-Za-z]{{1,3}}|\$?\d+:\$?\d+)(?!{NAME_REST}|[(\[!])"
    rf"|(?P<lead>{_PREFIX})?(?P<word>(?:{NAME_FIRST}|\\)(?:{NAME_REST}|[\\?])*)"
    r"|(?P<number>\d[\d.]*(?:[Ee][+-]?\d+)?)")
_END = re.compile(r"(\$?)([A-Za-z]{1,3})?(\$?)(\d+)?$")
_BOOK = re.compile(r"\[(\d+)\](.*)$", re.S)
_LOGICAL = frozenset(("TRUE", "FALSE"))
_REAL_ERRORS = frozenset(("#NULL!", "#DIV/0!", "#VALUE!", "#NAME?", "#NUM!", "#N/A"))


def _split_prefix(prefix) -> tuple:
    """'[2]Data'! → (2, 'Data')."""
    if prefix is None:
        return None, None
    name = prefix[:-1]
    if name.startswith("'"):
        name = name[1:-1].replace("''", "'")
    m = _BOOK.match(name)
    return (int(m.group(1)), m.group(2)) if m else (None, name)


def _ends(area) -> tuple:
    out = []
    for part in area.split(":"):
        fc, col, fr, row = _END.match(part).groups()
        if col is None:                                  # 5:$5 — $ 는 행의 것이다
            fc, fr = "", fc or fr
        out.append((fc, column_index_from_string(col) if col else None, fr, int(row) if row else None))
    return tuple(out)


def _is_name(area) -> bool:
    """셀 주소처럼 보여도 시트의 끝을 넘으면 이름이다(YTD2026)."""
    (_a, col, _b, row), *more = _ends(area)
    return not more and "$" not in area and (col > MAX_COL or not 1 <= row <= MAX_ROW)


@functools.lru_cache(maxsize=4096)
def scan(body: str) -> tuple:
    """수식('=' 없이) → 조각들."""
    out, i, text = [], 0, []

    def flush():
        if text:
            out.append(Token("text", "".join(text)))
            text.clear()
    while i < len(body):
        m = _TOKEN.match(body, i)
        if m is None:
            ch = body[i]
            if ch in "()":
                flush()
                out.append(Token("open" if ch == "(" else "close", ch))
            elif ch == "[":                              # 이름 없는 표 참조 · [책]시트 — 파일에는 이렇게 적히지 않는다
                flush()
                out.append(Token("bad", BOOK if re.match(r"\[[^\]]*\][^\[\],()]*!", body[i:]) else TABLE))
            elif ch == "#":                              # 스필 참조 A1#
                flush()
                out.append(Token("bad", KIND))
            else:
                text.append(ch)
            i += 1
            continue
        i = m.end()
        if m.group("error"):
            if m.group("error").upper() in _REAL_ERRORS:
                text.append(m.group("error"))
            else:
                flush()
                out.append(Token("bad", KIND))
            continue
        flush()
        if m.group("string"):
            out.append(Token("string", m.group()))
        elif m.group("number"):
            out.append(Token("number", m.group()))
        elif m.group("area") and not _is_name(m.group("area")):
            out.append(Token("ref", m.group("area"), *_split_prefix(m.group("prefix")), _ends(m.group("area"))))
        else:
            word, (book, sheet) = m.group("word") or m.group("area"), _split_prefix(m.group("lead") or m.group("prefix"))
            if body[i:i + 1] == "(":
                i += 1
                out.append(Token("func", word, book, sheet))
            elif body[i:i + 1] == "[":
                end = _bracket_end(body, i)
                out.append(Token("table", word + body[i:end], book, sheet))
                i = end
            elif sheet is None and word.upper() in _LOGICAL:
                out.append(Token("number", word))
            else:
                out.append(Token("name", word, book, sheet))
    flush()
    return tuple(out)


def shifted(ends, dr: int, dc: int) -> tuple:
    """공유 수식의 뒤 칸 — 주인에서 떨어진 만큼 상대 참조를 옮긴다. 시트를 벗어나면 Excel 처럼 반대쪽 끝에서 잇는다."""
    if not (dr or dc):
        return ends
    return tuple((fc, col if fc or not col else (col + dc - 1) % MAX_COL + 1,
                  fr, row if fr or not row else (row + dr - 1) % MAX_ROW + 1) for fc, col, fr, row in ends)


def render(formula) -> str:
    """(본문, 행 차이, 열 차이) → 그 셀의 수식 글자."""
    body, dr, dc = formula
    if not (dr or dc):
        return body
    out = []
    for tok in scan(body):
        if tok.kind == "ref":
            lead = "" if tok.sheet is None else write_prefix(tok.book, tok.sheet)
            out.append(lead + write_ends(shifted(tok.ends, dr, dc)))
        elif tok.kind == "func":
            out.append(write_prefix(tok.book, tok.sheet) + tok.text + "(")
        elif tok.kind == "bad":
            return ""                                     # 적는 방법을 모르는 조각 — 옮기지도 않는다
        else:
            out.append(("" if tok.sheet is None else write_prefix(tok.book, tok.sheet)) + tok.text)
    return "".join(out)


def write_ends(ends) -> str:
    return ":".join((fc + get_column_letter(col) if col else "") + (fr + str(row) if row else "")
                    for fc, col, fr, row in ends)


_BARE_SHEET = re.compile(r"[^\W\d][\w.]*$")
_LIKE_CELL = re.compile(r"(?:[A-Za-z]{1,3}\d+|[Rr]\d*(?:[Cc]\d*)?|[Cc]\d*)$")


def write_prefix(book, sheet) -> str:
    """시트 접두 — 따옴표는 받는 이름으로 다시 정한다."""
    if sheet is None:
        return ""
    lead = f"[{book}]" if book else ""
    if _BARE_SHEET.match(sheet) and not _LIKE_CELL.match(sheet) and sheet.upper() not in _LOGICAL:
        return f"{lead}{sheet}!"
    return "'" + lead + sheet.replace("'", "''") + "'!"


# ── 줄의 짝 ──────────────────────────────────────────────────────────────────

# first · last = 받는 쪽의 첫 줄과 끝 줄, same = 소스와 같은 모양인가(빠지거나 끼거나 자리를 바꾼 줄이 없음)
Span = namedtuple("Span", "first last same")


class LineMap:
    """한 축(행 또는 열)의 짝 — 소스의 줄이 저장이 끝난 받는 파일의 몇 번째 줄인가.

    lines = 비교한 소스 줄들, to = {소스 줄: 받는 줄}(이번에 붙은 새 행도 든다. 지워진 행은 빠진다),
    only = 받는 파일에만 있는 줄들, head = 머리글 줄 수, limit = 마지막 번호.
    범위마다 줄을 훑지 않도록 누적 합을 만들어 둔다(수식 10만 개가 큰 범위를 가리켜도 된다)."""

    def __init__(self, lines, to, only=(), head=0, limit=MAX_ROW):
        self.head, self.limit = head, limit
        S = self.S = max(lines, default=0)
        T = max(max(to.values(), default=0), max(only, default=0))
        self.to = go = [0] * (S + 2)
        self.own = own = [0] * (T + 2)                    # 0 빈 줄 · -1 받는 파일에만 있는 줄 · 양수 짝인 소스 줄
        self.here = here = bytearray(S + 2)
        for s in lines:
            here[s] = 1
        for t in only:
            own[t] = -1
        for s, t in to.items():
            go[s], own[t] = t, s
        self.T = T
        self.paired, self.filled, self.breaks = ([0] * (S + 2) for _ in range(3))
        self.above_here, self.above_to = [0] * (S + 2), [0] * (S + 2)
        self.turns, last, shift = [0] * (S + 2), 0, None      # 누적 합 — 바로 앞의 짝보다 위로 간 줄 수
        for s in range(1, S + 1):
            t = go[s]
            self.paired[s] = self.paired[s - 1] + (t > 0)
            self.filled[s] = self.filled[s - 1] + here[s]
            self.breaks[s] = self.breaks[s - 1]
            if here[s]:                                   # 빈 줄은 앞줄을 따른다
                d = t - s if t else None
                self.breaks[s] += d is None or d != shift
                shift = d
            self.above_here[s] = s if here[s] else self.above_here[s - 1]
            self.above_to[s] = s if t else self.above_to[s - 1]
            self.turns[s] = self.turns[s - 1] + (0 < t < last)
            last = t or last
        self.ordered_all = not self.turns[S]
        self.below_here, self.below_to = [0] * (S + 3), [0] * (S + 3)
        for s in range(S, 0, -1):
            self.below_here[s] = s if here[s] else self.below_here[s + 1]
            self.below_to[s] = s if go[s] else self.below_to[s + 1]
        n = len(own)
        self.t_paired, self.t_only, self.t_up, self.t_down = [0] * n, [0] * n, [0] * n, [0] * (n + 1)
        for t in range(1, n):
            self.t_paired[t] = self.t_paired[t - 1] + (own[t] > 0)
            self.t_only[t] = self.t_only[t - 1] + (own[t] < 0)
            self.t_up[t] = t if own[t] > 0 else self.t_up[t - 1]
        for t in range(n - 1, 0, -1):
            self.t_down[t] = t if own[t] > 0 else self.t_down[t + 1]
        self.identity = not self.t_only[-1] and all(go[s] == s for s in range(1, S + 1) if here[s])
        self._blocks, self._spans, self._window = None, {}, None

    def one(self, s):
        """줄 하나. 갈 곳이 없으면 None."""
        if s > self.S:                                    # 마지막 줄 아래
            return s if s > self.T else min(self.T + s - self.S, self.limit)
        if self.here[s]:
            return self.to[s] or None
        p, q = self.above_here[s], self.below_here[s]     # 가운데 빈 줄 — 가까운 짝에서 떨어진 만큼, 그 자리도 비었을 때만
        if p == 0 or self.to[p]:
            t = (self.to[p] if p else 0) + s - p
            if self._blank(t - (s - p) + 1, t):
                return t
        if q and self.to[q]:
            t = self.to[q] - (q - s)
            if t > 0 and self._blank(t, self.to[q] - 1):
                return t
        return None

    def _blank(self, a, b) -> bool:
        b = min(b, self.T)
        return a > b or (self.t_paired[b] == self.t_paired[a - 1] and self.t_only[b] == self.t_only[a - 1])

    def _ends_of(self, lo, hi) -> tuple:
        """[lo, hi] 에서 짝지은 받는 줄의 (최소, 최대)."""
        if self.ordered_all:
            return self.to[self.below_to[lo]], self.to[self.above_to[hi]]
        size = 256                                        # 순서가 바뀐 시트 — 256줄 묶음마다 미리 센 표로
        if self._blocks is None:
            lows, highs = [], []
            for i in range(0, self.S + 1, size):
                part = [t for t in self.to[i:min(i + size, self.S + 1)] if t]
                lows.append(min(part, default=self.limit + 1))
                highs.append(max(part, default=0))
            self._blocks = [lows], [highs]
            for table, pick in zip(self._blocks, (min, max)):
                k = 1
                while 2 * k <= len(lows):
                    row = table[-1]
                    table.append([pick(row[i], row[i + k]) for i in range(len(row) - k)])
                    k *= 2
        lows, highs = self._blocks
        i, j = lo // size, hi // size
        part = self.to[lo:hi + 1] if i == j else self.to[lo:(i + 1) * size] + self.to[j * size:hi + 1]
        found = [t for t in part if t]
        a, b = min(found, default=self.limit + 1), max(found, default=0)
        if j - i > 1:
            k = (j - i - 1).bit_length() - 1
            a = min(a, lows[k][i + 1], lows[k][j - (1 << k)])
            b = max(b, highs[k][i + 1], highs[k][j - (1 << k)])
        return a, b

    def span(self, lo, hi, own=0, hint=None, stacked=True) -> Span:
        """줄 범위 [lo, hi] 가 옮겨 간 자리. 옮길 수 없으면 Refuse.

        범위 안에서 짝지은 줄들의 처음부터 끝까지다. 그 사이에 소스에서는 범위 밖이던 줄이 끼면 옮길 수 없다(RANGE).
        범위의 경계에 붙은 '받는 파일에만 있는 줄' 은, 받는 셀의 지금 수식이 거기까지 보고 있거나(hint) 범위가 머리글 바로
        아래에서 시작하거나 합계 셀에 붙어 있으면 함께 넣는다 — 빼면 받는 파일의 합계에서 그 행이 빠진다.
        own = 그 수식이 있는 소스 줄, stacked = 그 수식이 참조하는 열에 있나, hint = (첫 줄, 끝 줄)."""
        key = lo, hi, own if own in (lo, hi, lo - 1, hi + 1) else 0, hint, stacked
        got = self._spans.get(key)
        if got is None:
            if len(self._spans) > 50000:
                self._spans.clear()
            try:
                got = self._span(lo, hi, own, hint, stacked)
            except Refuse as e:
                got = e.args[0]
            self._spans[key] = got
        if isinstance(got, str):
            raise Refuse(got)
        return got

    def _span(self, lo, hi, own, hint, stacked):
        if lo == 1 and hi >= self.limit:
            return Span(1, self.limit, self.identity)
        tail, top = hi > self.S, min(hi, self.S)
        m = self.paired[top] - self.paired[lo - 1] if lo <= top else 0
        if not m:
            if lo <= top and self.filled[top] != self.filled[lo - 1]:
                raise Refuse(ROW)                         # 범위의 줄이 모두 소스에만 있다
            a, b = self.one(lo), self.one(hi)             # 빈 줄뿐인 범위
            if a is None or b is None or a > b or not self._blank(a, b):
                raise Refuse(ROW)
            return Span(a, b, b - a == hi - lo)
        a, b = self._ends_of(lo, top)
        if tail:
            b = self.T
        if self.t_paired[b] - self.t_paired[a - 1] != m:  # 범위 밖이던 줄이 끼어든다 — 수식 자신의 줄도 여기서 걸린다
            raise Refuse(RANGE)
        a = self._first(a, lo, own, hint, stacked)
        if not tail:
            b, room = self._last(b, hi, own, hint, stacked)
        lost = self.filled[top] - self.filled[lo - 1] - m
        first = self.below_here[lo]
        same = (not lost and self.t_only[min(b, self.T)] == self.t_only[a - 1]
                and self.breaks[top] == self.breaks[first] and a - lo == self.to[first] - first)
        if tail:                                          # 크기를 지키되 마지막 줄까지는 덮는다. 시트의 끝은 그대로 끝이다
            keep = hi + a - lo
            b = self.limit if hi >= self.limit else min(keep if keep >= self.T else self.T + hi - self.S, self.limit)
        else:
            same = same and b - a == hi - lo
        return Span(a, b, bool(same))

    def _first(self, a, lo, own, hint, stacked):
        roof = self.t_up[a - 1]                           # 바로 위의 짝 — 그 사이는 받는 파일에만 있는 줄이거나 빈 줄이다
        if self.t_only[a - 1] == self.t_only[roof]:       # 빈 줄뿐 — 소스 범위의 위에 있던 만큼 둔다
            return a - min(self.below_here[lo] - lo, a - 1 - roof)
        if hint and roof < hint[0] <= a:
            return hint[0]
        if lo != own and (lo == 1 or not self.here[lo - 1] or not self.here[lo]
                          or ((lo - 1 <= self.head or (lo - 1 == own and stacked)) and roof == self.to[lo - 1])):
            while a - 1 > roof and self.own[a - 1]:
                a -= 1
        return a

    def _last(self, b, hi, own, hint, stacked) -> tuple:
        floor = self.t_down[b + 1] or self.T + 1
        total = hi + 1 == own and stacked and floor == self.to[own]       # 범위가 합계의 바로 위에서 끝난다
        if self.t_only[floor - 1] == self.t_only[b]:
            room = floor - 1 - b if floor <= self.T else self.limit
            return (floor - 1 if total and not self.here[hi] else b + min(hi - self.above_here[hi], room)), room
        if hint and b <= hint[1] < floor:
            return hint[1], 0
        if total:
            return floor - 1, 0
        if hi != own and (hi == self.S or not self.here[hi + 1] or not self.here[hi]):
            while b + 1 < floor and self.own[b + 1]:
                b += 1
        return b, 0

    def pieces(self, lo, hi, own=0, hint=None, stacked=True, limit: int = 8) -> list:
        """나뉜 범위 → 이어진 조각들 [(첫 줄, 끝 줄)]. 합계 아래에 새 행이 붙었을 때 SUM(E7:E12,E16) 으로 쓴다.
        받는 셀의 지금 수식이 보던 줄과, 머리글 · 합계까지의 줄은 span 처럼 함께 넣는다."""
        top = self.to[lo - 1] if lo - 1 <= self.head or lo - 1 == own and stacked else 0
        end = self.to[own] if hi + 1 == own and stacked else 0
        hi = min(hi, self.S)
        if self._window is None:
            self._line = [0, *(t for t in range(1, self.T + 1) if self.own[t] > 0)]     # 몇 번째 짝 → 받는 줄
            self._window = [1, 0, bytearray(len(self._line) + 1), [], []]
        w = self._window                                  # [첫 줄, 끝 줄, 든 짝, 조각의 처음들, 조각의 끝들] — 누계는 한 줄씩 늘어난다
        if hi < w[0] or lo > w[1] or abs(lo - w[0]) + abs(hi - w[1]) > hi - lo:
            w[:] = [lo, lo - 1, bytearray(len(self._line) + 1), [], []]
        while w[1] < hi:
            w[1] += 1
            self._slide(w[1], True)
        while w[0] > lo:
            w[0] -= 1
            self._slide(w[0], True)
        while w[1] > hi:
            self._slide(w[1], False)
            w[1] -= 1
        while w[0] < lo:
            self._slide(w[0], False)
            w[0] += 1
        if len(w[3]) > limit:
            raise Refuse(RANGE)
        out = []
        for a, b in ((self._line[a], self._line[b]) for a, b in zip(w[3], w[4])):
            roof, floor = self.t_up[a - 1], self.t_down[b + 1]
            a = roof + 1 if roof and roof == top else hint[0] if hint and roof < hint[0] < a else a
            b = floor - 1 if floor and floor == end else hint[1] if hint and b < hint[1] < (floor or self.T + 1) else b
            out.append((a, b))
        return out

    def _slide(self, s, add) -> None:
        """소스 줄 s 를 조각들에 넣거나 뺀다."""
        if not self.to[s]:
            return
        k, (_lo, _hi, has, starts, ends) = self.t_paired[self.to[s]], self._window
        has[k] = add
        for side, near, ends_here in ((starts, k + 1, k - 1), (ends, k - 1, k + 1)):
            if has[near]:                                 # 이어진 이웃의 경계가 옮겨 간다
                i = bisect.bisect_left(side, near if add else k)
                if has[ends_here]:
                    side[i:i + add] = [] if add else [near]
                else:
                    side[i] = k if add else near
            elif not has[ends_here]:
                i = bisect.bisect_left(side, k)
                side[i:i + (not add)] = [k] if add else []

    def keeps(self, lo, hi, a, b) -> bool:
        """소스 [lo, hi] 의 짝이 모두 받는 [a, b] 안에 있나."""
        hi = min(hi, self.S)
        if lo > hi or self.paired[hi] == self.paired[lo - 1]:
            return True
        first, last = self._ends_of(lo, hi)
        return a <= first and last <= b

    def fixed(self, lo, hi) -> bool:
        """[lo, hi] 의 줄이 모두 제자리에 있고 받는 파일에만 있는 줄이 끼지 않았나."""
        top, first = min(hi, self.S), self.below_here[lo] if lo <= self.S else 0
        if self.t_only[min(hi, self.T)] != self.t_only[min(lo - 1, self.T)]:
            return False
        return not first or first > top or self.to[first] == first and self.breaks[top] == self.breaks[first]

    def ordered(self, lo, hi) -> bool:
        """그 범위에서 줄 순서가 그대로인가."""
        top = self.above_to[min(hi, self.S)]
        return top < lo or self.turns[top] == self.turns[self.below_to[lo]]


class ColMap(LineMap):
    """열의 짝 — 범위는 순서와 폭이 그대로여야 한다(VLOOKUP 의 열 번호가 어긋난다)."""

    def __init__(self, lines, to, only=()):
        super().__init__(lines, to, only, limit=MAX_COL)
        self._known = {}

    def cols(self, lo, hi) -> tuple:
        if lo == 1 and hi == MAX_COL:
            return lo, hi
        got = self._known.get((lo, hi))
        if got is None:
            a = self.one(lo)
            ok = a is not None and a + hi - lo <= MAX_COL and all(
                self.one(c) == a + c - lo for c in range(lo + 1, min(hi, self.S) + 1))
            got = self._known[lo, hi] = (a, a + hi - lo) if ok else ()
        if not got:
            raise Refuse(COL)
        return got


# ── 시트의 짝 ────────────────────────────────────────────────────────────────

_DIGIT = re.compile(r"['(]?[-+]?[.\d]").match
TEXT_MARK = "'"      # Pair 의 값 앞에 붙는 표지 — 글자로 저장된 숫자 · 날짜 · 참거짓. 보이는 것은 같아도 합계에 들지 않는다


def word(value) -> str:
    """찾는 값을 견줄 때의 글자 — 대소문자와 글자 숫자의 표지를 뗀다(COUNTIF 는 글자 "5" 와 숫자 5 를 모두 센다)."""
    return str(value).casefold().removeprefix(TEXT_MARK)


class Pair:
    """소스 시트와 저장이 끝난 받는 시트의 짝.

    name = 받는 시트 이름, rows · cols = LineMap · ColMap. 함께 저장하지 않는 시트는 None 이고 주소를 그대로 쓴다.
    src · dst = 두 파일의 값을 주는 함수(필요할 때 한 번 읽는다), gone = 받는 시트에서 지운 행 번호들(오름차순),
    hidden = 두 파일의 숨긴 행 번호들을 주는 함수."""

    def __init__(self, name, rows, cols, src, dst, gone=(), hidden=(tuple, tuple)):
        self.name, self.rows, self.cols, self.gone, self._hidden = name, rows, cols, gone, hidden
        self._load, self._grids, self._width = (src, dst), [None, None], None
        self._still, self._diffs, self._extra, self._found, self._last = {}, {}, {}, {}, {}

    def grid(self, i) -> list:
        if self._grids[i] is None:
            self._grids[i] = self._load[i]() or []
        return self._grids[i]

    def value(self, i, r, c) -> str:
        """i(0 소스 · 1 받는 파일)의 칸에 보이는 값."""
        g = self.grid(i)
        row = g[r - 1] if r <= len(g) else ()
        return row[c - 1] if c <= len(row) else ""

    def width(self) -> int:
        if self._width is None:
            self._width = max((len(row) for i in (0, 1) for row in self.grid(i)), default=0)
        return self._width

    def after(self, lo, hi) -> tuple:
        """저장하기 전의 받는 행 범위 → 지운 행만큼 당긴 범위."""
        return lo - bisect.bisect_left(self.gone, lo), hi - bisect.bisect_right(self.gone, hi)

    def still(self, c) -> bool:
        """행의 짝을 따라 움직이지 않은 열인가 — 표 옆에 따로 둔 조회표는 표의 행이 밀려도 제자리에 있다.

        짝을 따라 옮겨 간 행에서, 같은 번호의 행과 값이 같은 칸이 2개 이상이고 80% 이상이며 짝지은 행과 같은 칸보다
        많으면 그렇게 본다."""
        if self.rows is None:
            return False
        got = self._still.get(c)
        if got is None:
            stay = follow = seen = 0
            k = self.cols.one(c)
            if k is not None and not self.rows.identity:
                for s in range(1, self.rows.S + 1):
                    t = self.rows.to[s]
                    v = self.value(0, s, c) if t and t != s else ""
                    if v != "":
                        seen += 1
                        stay += v == self.value(1, s, k)
                        follow += v == self.value(1, t, k)
            got = self._still[c] = stay >= 2 and stay * 5 >= seen * 4 and stay > follow
        return got

    def _diff(self, c, still) -> list:
        """누적 합 [소스 행] = 저장한 뒤의 값이 소스와 다른 행 수(짝이 없는 행도 든다). still = 같은 번호의 행끼리 견준다."""
        got = self._diffs.get((c, still))
        if got is None:
            n = max(len(self.grid(0)), len(self.grid(1)) if self.rows is None else self.rows.S)
            k, got = c if self.cols is None else self.cols.one(c), [0] * (n + 1)
            for r in range(1, n + 1):
                v, t = self.value(0, r, c), r if still or self.rows is None else self.rows.one(r)
                got[r] = got[r - 1] + (v != (self.value(1, t, k) if t and k else ""))
            self._diffs[c, still] = got
        return got

    def _more(self, k) -> list:
        """누적 합 [받는 행] = 받는 열 k 에 값이 있는 '받는 파일에만 있는 행' 수."""
        got = self._extra.get(k)
        if got is None:
            own = self.rows.own
            got = self._extra[k] = [0] * len(own)
            for t in range(1, len(own)):
                got[t] = got[t - 1] + (own[t] < 0 and self.value(1, t, k) != "")
        return got

    def _spots(self, src, dst):
        """그 범위의 열마다 ((소스 누적 합, 첫 행, 끝 행), (받는 누적 합, 첫 행, 끝 행) 또는 None)."""
        c1, c2, lo, hi = src
        for c in range(c1, min(c2, self.width()) + 1):
            still = src[2:] == dst[2:] and self.still(c)  # 수식의 행을 따라간 참조는 움직이지 않은 열이라도 간 곳과 견준다
            d = self._diff(c, still)
            more = None
            if self.rows is not None and dst[2] != dst[3] and not still and (k := self.cols.one(c)):
                e = self._more(k)
                more = e, dst[2], min(dst[3], len(e) - 1)
            yield (d, lo, min(hi, len(d) - 1)), more

    def changed(self, src, dst) -> bool:
        """참조한 범위의 값이 저장한 뒤에 소스와 다른가 — 값이 바뀐 행, 짝이 없어 빠진 행, 받는 파일에만 있는 행."""
        got = self._last.get((src, dst))                  # 표 전체를 보는 조회는 셀마다 같은 범위를 묻는다
        if got is None:
            if len(self._last) > 1000:
                self._last.clear()
            got = self._last[src, dst] = any(a <= b and d[b] != d[a - 1]
                                             for spot in self._spots(src, dst) for d, a, b in filter(None, spot))
        return got

    def repeats(self, c, lo, hi, keys) -> bool:
        """소스의 열 c, 그 행들에 찾는 값이 두 번 넘게 있나 — 행의 순서가 달라지면 먼저 찾는 행도 달라진다."""
        rows = self._found.get(("rows", c))
        if rows is None:
            rows = self._found["rows", c] = {}
            for r in range(1, len(self.grid(0)) + 1):
                rows.setdefault(word(self.value(0, r, c)), []).append(r)
        return any(bisect.bisect_right(at, hi) - bisect.bisect_left(at, lo) > 1 for at in (rows.get(k, ()) for k in keys))

    def hides(self, src) -> bool:
        """참조한 행 가운데 한 파일에서만 숨긴 것이 있나 — SUBTOTAL · AGGREGATE 는 숨긴 행을 빼고 계산한다."""
        d = self._found.get("hides")
        if d is None:
            a, b = (frozenset(f()) for f in self._hidden)
            d = [0]
            for r in range(1, max((*a, *b, self.rows.S if self.rows and b else 0)) + 1) if a or b else ():
                t = self.rows.one(r) if self.rows else r
                d.append(d[-1] + (t is not None and (r in a) != (t in b)))
            self._found["hides"] = d
        hi = min(src[3], len(d) - 1)
        return src[2] <= hi and d[hi] != d[src[2] - 1]

    def touches(self, src, dst, keys) -> bool:
        """달라진 행에 찾는 값(소문자)이 있나 — 없으면 조회 결과는 그대로다."""
        for spot in self._spots(src, dst):
            for i, part in enumerate(spot):
                if part:
                    d, a, b = part
                    words = self._words(d, i)
                    for at in filter(None, map(words.get, keys)):
                        if bisect.bisect_right(at, b) > bisect.bisect_left(at, a):
                            return True
        return False

    def _words(self, d, i) -> dict:
        """누적 합 d 에서 달라진 행들에 있는 글자(소문자) → 그 행들. 누계처럼 범위가 셀마다 달라도 열마다 한 번만 만든다."""
        got = self._found.get(("words", id(d)))
        if got is None:
            got = self._found["words", id(d)] = {}
            for r in range(1, len(d)):
                if d[r] != d[r - 1]:
                    for j, n in ((1, r),) if i else ((0, r), (1, self.rows.one(r) if self.rows else r)):
                        g = self.grid(j)
                        for v in g[n - 1] if n and n <= len(g) else ():
                            got.setdefault(word(v), []).append(r)
        return got

    # 함께 저장하지 않는 시트 — 주소를 그대로 써도 같은 자리인가 ──────────────────
    def same_place(self, c1, c2, lo, hi) -> bool:
        """그 주소의 칸이 두 파일에서 같은 자리인가. 값이 모두 같으면 그렇다. 다르면 그 줄의 이름(행의 첫 값 · 열의 첫 값)이
        같을 때만 — 값만 바뀐 것이다. 행이 끼워진 시트의 같은 주소는 다른 항목이다."""
        key = "place", c1, c2, lo, hi
        got = self._found.get(key)
        if got is None:
            got = self._found[key] = self._same_place(c1, c2, lo, hi)
        return got

    def _same_place(self, c1, c2, lo, hi) -> bool:
        n, width = max(len(self.grid(0)), len(self.grid(1))), self.width()
        if lo == 1 and hi >= n:                           # 열 전체, 또는 두 파일의 데이터를 모두 덮는 범위
            return all(self._label(1, c, (0, 1)) for c in range(c1, min(c2, width) + 1)) if c1 > 1 or c2 < width else True
        if hi >= n and lo < hi and not self.changed((c1, c2, 1, lo - 1), (c1, c2, 1, lo - 1)):
            return True                                   # 머리글이 같고 그 아래를 모두 덮는다
        if lo == hi and c1 == c2 and self._other_item(lo):
            return False
        box = c1, c2, lo, min(hi, n)
        if not self.changed(box, box):
            return True
        rows = [lo] if lo == hi or hi >= n else [lo, hi]
        cols = [c1] if c1 == c2 else [c1, min(c2, width)]
        return all(self._label(r, c1, (1, 0), c1 == c2) for r in rows) and all(self._label(lo, c, (0, 1)) for c in cols)

    def _other_item(self, r) -> bool:
        """소스의 그 행이 받는 파일에서 다른 자리에 있나 — 번호와 값이 우연히 같아도 다른 항목이다. 그 행의 글자 칸들이 두 파일에
        하나씩만 있을 때 이름으로 본다(여러 행에 되풀이되는 분류는 이름이 아니다)."""
        rows = self._found.get("texts")
        if rows is None:
            rows = self._found["texts"] = [[tuple((c, v) for c, v in enumerate(row) if v and not _DIGIT(v)) for row in self.grid(i)]
                                           for i in (0, 1)]
            once = [{t for t, n in Counter(part).items() if n == 1} for part in rows]
            rows.append(once[0] & once[1])
        mine, other = (rows[i][r - 1] if r <= len(rows[i]) else () for i in (0, 1))
        return mine != other and mine in rows[2] and bool(mine)

    def _label(self, r, c, step, single=False) -> bool:
        """행(step=(1, 0))이나 열(step=(0, 1))의 이름이 두 파일에서 같은가 — 그 줄에서 처음 나오는 값이다."""
        found = []
        for i in (0, 1):
            if step[0]:
                line = self.grid(i)[r - 1] if r <= len(self.grid(i)) else ()
                found.append(next(((k, v) for k, v in enumerate(line, 1) if v != "" and not (single and k == c)), None))
            else:
                found.append(next(((k, v) for k in range(1, r) if (v := self.value(i, k, c)) != ""), None))
        if step[0]:
            return found[0] is not None and found[0] == found[1]
        return found[0] == found[1]


# ── 함수 ─────────────────────────────────────────────────────────────────────

_NEW = re.compile(r"(?:_xlfn\.|_xlws\.)+", re.I)
# openpyxl 의 목록에 없는 Excel 기본 함수
_MORE = ("DATESTRING DBCS NUMBERSTRING ROUNDBAHTDOWN ROUNDBAHTUP THAIDAYOFWEEK THAIDIGIT THAIMONTHOFYEAR THAINUMSOUND "
         "THAINUMSTRING THAISTRINGLENGTH THAIYEAR USDOLLAR")
_POSITION = frozenset("ROW ROWS COLUMN COLUMNS".split())                   # 참조한 칸의 자리만 쓴다
_FREE = frozenset("OFFSET INDIRECT ADDRESS".split())                       # 어디를 볼지 글자만으로 알 수 없다
_ANYWHERE = frozenset("INDIRECT CELL SHEET SHEETS".split())                # 두 파일을 견주어도 알 수 없는 것
_VISIBLE = frozenset("SUBTOTAL AGGREGATE".split())                         # 숨긴 행을 뺀다
_NEVER = frozenset("ANCHORARRAY GETPIVOTDATA".split())
# 조건에 맞는 행만 쓴다 — 달라진 행에 찾는 값이 없으면 결과는 그대로다
_PICK = frozenset("""VLOOKUP HLOOKUP XLOOKUP LOOKUP MATCH XMATCH INDEX SUMIF SUMIFS COUNTIF COUNTIFS AVERAGEIF AVERAGEIFS
MAXIFS MINIFS""".split())
_SEARCH = frozenset("VLOOKUP HLOOKUP LOOKUP MATCH XLOOKUP XMATCH".split())  # 정렬 순서에 달릴 수 있다
# 인수를 이어진 조각으로 나눠 써도 되는 함수, 그리고 범위마다 따로 계산하는 함수(크기를 맞출 필요가 없다)
_JOIN = frozenset("SUM SUMSQ SUBTOTAL AVERAGE AVERAGEA COUNT COUNTA MIN MINA MAX MAXA PRODUCT".split())
_ALONE = _JOIN | frozenset("""COUNTBLANK COUNTIF MEDIAN MODE LARGE SMALL RANK RANK.EQ RANK.AVG STDEV STDEV.S STDEV.P STDEVP
VAR VAR.S VAR.P VARP AND OR ROWS COLUMNS ROW COLUMN VLOOKUP HLOOKUP AGGREGATE PERCENTILE PERCENTILE.INC PERCENTILE.EXC
QUARTILE QUARTILE.INC QUARTILE.EXC NPV IRR CONCAT TEXTJOIN""".split())
# 행의 순서에 결과가 달리지 않는 함수(범위를 받지 않는 함수도 든다)
_UNORDERED = _PICK | _ALONE - frozenset(("NPV", "IRR", "CONCAT", "TEXTJOIN")) | frozenset("""IF IFERROR IFNA NOT ROUND ROUNDUP
ROUNDDOWN ABS INT MOD LEN LEFT RIGHT MID TRIM UPPER LOWER VALUE TEXT ISBLANK ISNUMBER ISTEXT ISERROR ISNA SUMPRODUCT DATE YEAR
MONTH DAY TODAY NOW N T SUBSTITUTE FIND SEARCH POWER SQRT""".split())
# 여러 범위의 같은 번째 행끼리 짝짓는 함수
_TOGETHER = frozenset("""SUMPRODUCT SUMIF SUMIFS COUNTIFS AVERAGEIF AVERAGEIFS MAXIFS MINIFS LOOKUP XLOOKUP""".split())
_COMPARED = re.compile(r'[<>=*?~]')
_FOLD = _ALONE & _UNORDERED | _TOGETHER                                    # 범위를 값 하나로 줄이는 함수
_LOOK = frozenset("VLOOKUP HLOOKUP XLOOKUP INDEX MATCH XMATCH".split())    # 끝에 열이 더 있어도 찾는 열은 그대로다


@functools.lru_cache(maxsize=1)
def _builtins() -> frozenset:
    from openpyxl.utils import FORMULAE
    return frozenset(FORMULAE) | frozenset(_MORE.split())


@functools.lru_cache(maxsize=1024)
def _plain_name(func: str) -> str:
    return _NEW.sub("", func).upper()


# ── 옮기기 ───────────────────────────────────────────────────────────────────

# 참조한 범위 하나 — src · dst = (첫 열, 끝 열, 첫 행, 끝 행), pick = 조건으로 고르는 함수의 인수인가,
# base = OFFSET · INDEX 가 어느 칸을 볼지 정하는 데만 쓰나
Box = namedtuple("Box", "pair src dst pick base", defaults=(False,))
# text = 옮긴 수식, risky = 자리에 기대어 결과가 달라질 수 있나,
# boxes = 참조한 것 [Box | ("name", 이름, 소스 시트, 받는 시트) | ("book", 소스 번호, 받는 번호, 시트, 범위)
#                  | ("table", 표, 대괄호 부분, 소스 행, 받는 행, 행 순서도 보나, 숨긴 행을 빼나)],
# keys = 조회에서 찾는 값들(알 수 없으면 None)
Moved = namedtuple("Moved", "text risky boxes keys")


class Mover:
    """한 시트의 수식을 옮긴다.

    here = 이 시트의 Pair, own_name = 소스에서 이 시트의 이름, pair_of(소스 시트 이름) = Pair(없으면 Refuse),
    books = {소스의 외부 통합문서 번호: 받는 파일의 번호}, world = 저장이 끝난 통합문서(이름 · 표 · 머리글),
    same_sheets(접두) = 3차원 참조가 두 파일에서 같은 시트들을 보나."""

    def __init__(self, here: Pair, own_name, pair_of, books, world, same_sheets=None):
        self.here, self.own_name, self.pair_of, self.books, self.world = here, own_name, pair_of, books, world
        self.same_sheets = same_sheets

    def pair(self, tok) -> Pair:
        if tok.sheet is None or tok.sheet.casefold() == (self.own_name or "").casefold():
            return self.here
        return self.pair_of(tok.sheet)

    def __call__(self, formula, at, own, now=None) -> Moved:
        """formula = (본문, 행 차이, 열 차이), at = 소스 (행, 열), own = 받는 (행, 열), now = 저장하기 전에 받는 셀에 있던 수식."""
        body, dr, dc = formula
        toks = scan(body)
        hints = self._hints(toks, now)
        mine = () if self.here.rows.identity else [
            _area(e)[:2] for t in toks if t.kind == "ref" and (t.sheet is None or t.sheet == self.own_name)
            for e in (shifted(t.ends, dr, dc),) if any(row == at[0] and not fr for _fc, _c, fr, row in e)]
        out, calls, boxes, sizes, spans, placed, folds = [], [], [], {}, set(), {}, [0]
        risky = False
        for i, tok in enumerate(toks):
            kind = tok.kind
            if kind == "ref":
                ends = shifted(tok.ends, dr, dc)
                text, loose = self._ref(tok, ends, at, own, hints.get(i), calls, self._alone(toks, i), boxes,
                                        sizes.setdefault(folds[-1], {}), spans, mine)
                risky = risky or loose
                if _is_base(toks, i, calls) and isinstance(boxes[-1], Box):
                    boxes[-1] = boxes[-1]._replace(base=True)
                placed[i] = boxes[-1] if boxes else None
                out.append(text)
            elif kind == "func":
                out.append(self._func(tok, boxes) + "(")
                calls.append(_plain_name(tok.text))
                folds.append(i if calls[-1] in _FOLD or calls[-1] == "INDEX" else folds[-1])
            elif kind == "open":
                calls.append(calls[-1] if calls else "")
                folds.append(folds[-1])
                out.append("(")
            elif kind == "close":
                if calls:
                    calls.pop()
                    folds.pop()
                out.append(")")
            elif kind == "name":
                out.append(self._name(tok, boxes))
            elif kind == "table":
                out.append(self._table(tok, at, own, boxes))
            elif kind == "bad":
                raise Refuse(tok.text)
            else:
                out.append(tok.text)
        text = "".join(out)
        if len(text) > MAX_FORMULA:
            raise Refuse(LIMIT)
        if any(len(s) > 1 for call in sizes.values() for s in call.values()):   # SUMPRODUCT(C2:C9, D3:D10) — 한쪽만 늘면 #VALUE! 이다
            raise Refuse(RANGE)
        funcs = {_plain_name(t.text) for t in toks if t.kind == "func"}
        wide, sure = _sum_boxes(toks, placed)
        if not sure:                                      # 더하는 칸이 옮긴 첫 칸에서 이어지지 않는다
            raise Refuse(RANGE)
        boxes += wide
        keys = self._keys(toks, funcs, dr, dc)
        return Moved(text, risky or self._depends_on_place(toks, funcs, spans, at, own, boxes, keys), _in_order(boxes, funcs), keys)

    # 조각마다 ────────────────────────────────────────────────────────────
    def _func(self, tok, boxes) -> str:
        if tok.sheet is not None or tok.book:
            raise Refuse(BOOK if tok.book else FUNCTION)
        name = _plain_name(tok.text)
        if name in _NEVER:
            raise Refuse(KIND)
        low = tok.text.casefold()
        if name not in _builtins() and not low.startswith(("_xlfn.", "_xlpm.")):      # 접두가 빠진 FILTER( 등도 여기서 걸린다
            if not self.world.has_name(tok.text, self.here.name):
                raise Refuse(FUNCTION)
            boxes.append(("name", tok.text, self.own_name, self.here.name))           # 이름으로 정의한 LAMBDA
        return tok.text

    def _name(self, tok, boxes) -> str:
        if tok.book:
            raise Refuse(BOOK)
        if tok.text.casefold().startswith("_xlpm."):
            return tok.text                               # LET · LAMBDA 의 변수
        sheet = self.here.name if tok.sheet is None else self.pair(tok).name
        if tok.sheet is None and self.world.table(tok.text):
            return tok.text
        if not self.world.has_name(tok.text, sheet):
            raise Refuse(NAME)
        boxes.append(("name", tok.text, self.own_name if tok.sheet is None else tok.sheet, sheet))
        return write_prefix(None, sheet if tok.sheet is not None else None) + tok.text

    def _table(self, tok, at, own, boxes) -> str:
        if tok.sheet is not None:
            raise Refuse(BOOK if tok.book else TABLE)
        name, spec = split_table(tok.text)
        table = self.world.table(name)
        if table is None or any(col.casefold() not in table.cols for col in table_columns(spec)):
            raise Refuse(TABLE)
        if "#totals" in spec.casefold() and not table.totals:      # 요약 행이 없으면 #REF! 가 된다
            raise Refuse(TABLE)
        if this_row(spec) and not (table.sheet == self.here.name and table.first <= own[0] <= table.last):
            raise Refuse(TABLE)
        boxes.append(("table", name, spec, *((at[0], own[0]) if this_row(spec) else (0, 0))))
        return tok.text

    def _alone(self, toks, i) -> bool:
        """그 참조가 함수의 인수 하나를 통째로 차지하나 — SUM(E7:E13, 3) 의 E7:E13."""
        before, after = (next((t for t in part if t.text.strip()), None) for part in (toks[:i][::-1], toks[i + 1:]))
        return (before is not None and after is not None
                and (before.kind == "func" or before.kind == "text" and before.text.rstrip()[-1:] == ",")
                and (after.kind == "close" or after.kind == "text" and after.text.lstrip()[:1] == ","))

    def _ref(self, tok, ends, at, own, hint, calls, alone, boxes, sizes, spans, mine_cols) -> tuple:
        """(옮긴 참조, 자리가 달라져 결과를 알 수 없나). mine_cols = 수식이 자기 행에서 $ 없이 보는 열들 — 그 행을 따라간다."""
        if any((e[1] or 1) > MAX_COL or not 1 <= (e[3] if e[3] is not None else 1) <= MAX_ROW for e in ends):
            raise Refuse(LIMIT)
        func = calls[-1] if calls else ""
        if tok.book:
            book = self.books.get(tok.book)
            if not book:
                raise Refuse(BOOK)
            boxes.append(("book", tok.book, book, tok.sheet, _area(ends)))
            return write_prefix(book, tok.sheet) + write_ends(ends), False
        if tok.sheet is not None and ":" in tok.sheet:
            raise Refuse(KIND)                            # Jan:Mar!B2
        pair = self.pair(tok)
        prefix = write_prefix(None, None if tok.sheet is None else pair.name)
        one = len(ends) == 1
        (fa, c1, ga, r1), (fb, c2, gb, r2) = ends[0], ends[-1]
        lo_c, hi_c = (min(c1, c2), max(c1, c2)) if c1 else (1, MAX_COL)
        lo, hi = (min(r1, r2), max(r1, r2)) if r1 else (1, MAX_ROW)
        pick = func in _PICK
        if pair.rows is None:                             # 함께 저장하지 않는 시트 — 주소 그대로
            if not pair.same_place(lo_c, hi_c, lo, hi):
                raise Refuse(OTHER)
            if func not in _POSITION:
                boxes.append(Box(pair, (lo_c, hi_c, lo, hi), (lo_c, hi_c, lo, hi), pick))
            self._size(func, sizes, lo, hi, hi - lo)
            return prefix + write_ends(ends), False
        cols = (pair.cols.one(c1),) * 2 if one else pair.cols.cols(lo_c, hi_c)
        if cols[0] is None:
            raise Refuse(COL)
        whole = lo == 1 and hi >= MAX_ROW
        rowwise = mine_cols if pair is self.here and not (ga and gb) else ()
        still = {False} if whole else {pair.still(c) and not any(a <= c <= b for a, b in rowwise)
                                       for c in range(lo_c, min(hi_c, max(pair.cols.S, lo_c)) + 1)}
        if len(still) > 1:
            raise Refuse(RANGE)
        loose = False
        pieces = None
        if still == {True}:
            rows = lo, hi
        elif one:
            rows = (pair.rows.one(r1),) * 2
            if rows[0] is None:
                raise Refuse(ROW)
        else:
            mine = pair is self.here
            try:
                span = pair.rows.span(lo, hi, at[0] if mine else 0, hint, mine and lo_c <= at[1] <= hi_c)
                rows = span.first, span.last
                loose = not span.same
                spans.add((lo, hi, span.same, pair, func))
            except Refuse as e:
                if e.args[0] != RANGE or not (alone and func in _JOIN and c1 and r1):
                    raise
                pieces = pair.rows.pieces(lo, hi, at[0] if mine else 0, hint, mine and lo_c <= at[1] <= hi_c)
                rows = pieces[0][0], pieces[-1][1]
        if pair is self.here:
            covers = cols[0] <= own[1] <= cols[1] and (any(a <= own[0] <= b for a, b in pieces) if pieces
                                                       else rows[0] <= own[0] <= rows[1])
            if covers and func not in _POSITION and not (lo_c <= at[1] <= hi_c and lo <= at[0] <= hi):
                raise Refuse(CYCLE)
        if pieces:
            boxes += [Box(pair, (lo_c, hi_c, lo, hi), (*cols, a, b), False) for a, b in pieces]
            return ",".join(prefix + (write_ends(((fb, cols[1], gb, b),) if b == rows[1] else ((fa, cols[0], ga, a),))
                                      if a == b and c1 == c2 else self._write(ends, cols, (a, b), r1 > r2))
                            for a, b in pieces), False
        if func not in _POSITION:
            boxes.append(Box(pair, (lo_c, hi_c, lo, hi), (*cols, *rows), pick))
            if not one:
                self._size(func, sizes, lo, hi, rows[1] - rows[0])
        elif rows != (lo, hi) or cols != (lo_c, hi_c):
            loose = True                                  # ROW(A5) · ROWS(A$2:A5) — 번호 자체가 결과다
            return prefix + self._write(ends, cols, rows, (r1 or 0) > (r2 or 0)), True
        only = pair.cols.t_only                           # A:Z · 1:1 에 받는 파일에만 있는 열이 함께 든다
        grown = func not in _LOOK and only[min(cols[1], pair.cols.T)] != only[min(cols[0] - 1, pair.cols.T)]
        return prefix + self._write(ends, cols, rows, (r1 or 0) > (r2 or 0)), grown

    def _size(self, func, sizes, lo, hi, size) -> None:
        if hi > lo and func not in _ALONE and not (lo == 1 and hi >= MAX_ROW):
            sizes.setdefault(hi - lo, set()).add(size)

    @staticmethod
    def _write(ends, cols, rows, flip_rows) -> str:
        """$ 와 뒤집힌 순서(B$9:$B2)는 그대로 두고 번호만 바꾼다."""
        (fa, c1, ga, r1), (fb, c2, gb, r2) = ends[0], ends[-1]
        a, b = cols[::-1] if c1 and c1 > c2 else cols
        x, y = rows[::-1] if flip_rows else rows
        new = ((fa, a if c1 else None, ga, x if r1 else None), (fb, b if c1 else None, gb, y if r1 else None))
        return write_ends(new[:len(ends)])

    def stay(self, formula, at, own, now):
        """옮기지 않고 두는 받는 셀의 수식(배열 수식 등)이 참조하는 것들 → Moved(text 는 None). 알 수 없으면 None.

        now = 저장이 끝난 받는 셀의 수식 — formula 와 같은 식이고 자리만 다를 수 있다."""
        toks, other = scan(formula[0]), scan(now[0])
        if [t.kind for t in toks] != [t.kind for t in other]:
            return None
        boxes, calls, placed, sheets = [], [], {}, False
        for i, (a, b) in enumerate(zip(toks, other)):
            if a.kind in ("func", "open"):
                calls.append(_plain_name(a.text) if a.kind == "func" else calls[-1] if calls else "")
            elif a.kind == "close" and calls:
                calls.pop()
            elif a.kind == "ref" and a.book:
                boxes.append(("book", a.book, b.book, a.sheet, _area(shifted(a.ends, *formula[1:]))))
            elif a.kind == "ref" and not (calls and calls[-1] in _POSITION):
                src, dst = _area(shifted(a.ends, *formula[1:])), _area(shifted(b.ends, *now[1:]))
                try:
                    pairs = ([self.pair_of(name) for name in self.world.between(*a.sheet.split(":", 1))]
                             if a.sheet is not None and ":" in a.sheet else [self.pair(a)])
                except Refuse:
                    return None
                sheets = sheets or a.sheet is not None and ":" in a.sheet and not self.same_sheets(a.sheet)
                boxes += [Box(p, src, dst, bool(calls) and calls[-1] in _PICK) for p in pairs]
                placed[i] = boxes[-1]
            elif a.kind == "name" and not a.book and not a.text.casefold().startswith("_xlpm."):
                boxes.append(("name", a.text, self.own_name if a.sheet is None else a.sheet, b.sheet or self.here.name))
            elif a.kind == "table":
                name, spec = split_table(a.text)
                boxes.append(("table", name, spec, *((at[0], own[0]) if this_row(spec) else (0, 0))))
        funcs = {_plain_name(t.text) for t in toks if t.kind == "func"}
        mine = [b for b in boxes if isinstance(b, Box)]
        still = at == own and all(b.src == b.dst for b in mine)
        wide, sure = _sum_boxes(toks, placed)
        risky = (not sure or sheets or funcs & _ANYWHERE or funcs & _FREE and self._elsewhere(boxes) or _hidden_differs(boxes, funcs)
                 or not still and funcs & (_POSITION | _FREE | {"INDEX"})
                 # 소스에서 범위 안이던 행이 받는 수식의 범위 밖에 있다 — 새 행은 표 끝에 붙는다
                 or any(b.pair.rows is not None and not b.pair.rows.keeps(*b.src[2:], *b.dst[2:]) for b in mine))
        return Moved(None, bool(risky), _in_order(boxes + wide, funcs), self._keys(toks, funcs, *formula[1:]))

    # 결과가 달라질 수 있나 ────────────────────────────────────────────────
    def _depends_on_place(self, toks, funcs, spans, at, own, boxes, keys) -> bool:
        moved = not (self.here.rows.identity and self.here.cols.identity)
        if funcs & _ANYWHERE or _hidden_differs(boxes, funcs):
            return True
        finds = bool(funcs & {"MATCH", "XMATCH"}) != ("INDEX" in funcs)     # 몇 번째 열인지가 결과이거나, 그 번호로 고른다
        for i, tok in enumerate(toks):
            if finds and tok.kind == "ref" and not tok.book and tok.ends[0][1] is None and (
                    cols := self.pair(tok).cols) is not None and not cols.identity:
                return True                               # MATCH("금액", 1:1, 0) — 열이 끼면 번호가 달라진다
            if tok.kind == "func" and toks[i + 1:i + 2] and toks[i + 1].kind == "close":
                name = _plain_name(tok.text)
                if name == "ROW" and at[0] != own[0] or name == "COLUMN" and at[1] != own[1]:
                    return True
            if moved and tok.kind == "text" and tok.text.strip() == ":":
                return True                               # C2:INDEX(…) — 끝이 계산되는 범위
        if funcs & _FREE and (moved or self._elsewhere(boxes) or any(
                isinstance(b, Box) and b.pair.rows is not None and not b.pair.rows.identity for b in boxes)):
            return True
        loose = [s for s in spans if not s[2]]
        if not loose:
            return False
        if funcs - _UNORDERED - _POSITION and any(s[4] not in _FOLD for s in loose):
            return True                                   # CEILING(SUM(…), 10) 은 합계만 본다
        if funcs & {"MATCH", "XMATCH"} and "INDEX" not in funcs:
            return True                                   # 몇 번째 행인지가 결과다
        apart = len({s[:2] for s in spans}) > 1
        if funcs & _TOGETHER and apart:
            return True                                   # 어긋난 두 범위의 행끼리 짝짓는다
        if "INDEX" in funcs and (apart or not funcs & {"MATCH", "XMATCH"}):
            return True                                   # 범위의 몇 번째 행을 고른다
        if not funcs & _SEARCH or all(p.rows.ordered(lo, hi) for lo, hi, _same, p, _f in loose):
            return False
        return not keys or any(b.pick and b.src[2] != b.src[3] and b.pair.rows is not None
                               and b.pair.repeats(b.src[0], b.src[2], b.src[3], keys) for b in boxes if isinstance(b, Box))

    def _elsewhere(self, boxes) -> bool:
        """OFFSET 이 볼 수 있는 시트에 소스와 다른 값이 남아 있나 — 어느 칸을 보는지는 계산해야 안다."""
        area = 1, MAX_COL, 1, MAX_ROW
        return any(p.changed(area, area) for p in {id(p): p for p in (self.here, *(b.pair for b in boxes if isinstance(b, Box)))}.values())

    @staticmethod
    def _exact(toks) -> bool:
        """모든 찾기가 정확히 일치(마지막 인수가 0 · FALSE)인가."""
        open_at, good = [], True
        for i, tok in enumerate(toks):
            if tok.kind in ("func", "open"):
                open_at.append(_plain_name(tok.text) if tok.kind == "func" else "")
            elif tok.kind == "close" and open_at:
                name = open_at.pop()
                if name == "LOOKUP":
                    return False
                if name in ("VLOOKUP", "HLOOKUP", "MATCH"):
                    last = toks[i - 1]
                    good = good and last.kind == "number" and last.text.upper() in ("0", "FALSE")
        return good

    def _keys(self, toks, funcs, dr, dc):
        """조회에서 찾는 값들(소문자) — 셀 하나를 가리키는 참조의 값과 상수. 식으로 만든 값이면 알 수 없다(None)."""
        if (not funcs & _PICK or funcs - _UNORDERED or "HLOOKUP" in funcs or funcs & _SEARCH and not self._exact(toks)
                or "INDEX" in funcs and not funcs & {"MATCH", "XMATCH"} or _sideways(toks) or _computed(toks)
                or _apart(toks, dr)):
            return None
        keys, calls = set(), []
        for i, tok in enumerate(toks):
            if tok.kind == "text" and "&" in tok.text or tok.kind == "name":
                return None
            if tok.kind in ("func", "open"):
                calls.append(_plain_name(tok.text) if tok.kind == "func" else "")
            elif tok.kind == "close" and calls:
                calls.pop()
            elif tok.kind == "string":
                text = tok.text[1:-1].replace('""', '"')
                if _COMPARED.search(text):
                    return None
                keys.add(text.casefold())
            elif tok.kind == "number":                    # VLOOKUP 의 열 번호 등은 찾는 값이 아니다
                if toks[i - 1].kind == "func" or calls and calls[-1].endswith(("IF", "IFS")):
                    keys.add(tok.text.casefold())
            elif tok.kind == "ref" and len(tok.ends) == 1 and not tok.book:
                (_a, c, _b, r), = shifted(tok.ends, dr, dc)
                try:
                    v = word(self.pair(tok).value(0, r, c))
                except Refuse:
                    return None
                if _COMPARED.search(v):                   # 조건이 적힌 셀 — ">20"
                    return None
                keys.add(v)
        return keys - {""} or None

    def _hints(self, toks, now) -> dict:
        """받는 셀에 있던 수식이 같은 모양이면 {조각 번호: (첫 행, 끝 행)} — 범위의 끝을 정할 때 참고한다."""
        if not now or not now[0]:
            return {}
        other = scan(now[0])
        if len(other) != len(toks) or any(a.kind != b.kind or (a.text != b.text if a.kind not in ("ref", "name") else False)
                                          for a, b in zip(toks, other)):
            return {}
        out = {}
        for i, (a, b) in enumerate(zip(toks, other)):
            if a.kind == "ref":
                if (a.sheet is None) != (b.sheet is None) or len(a.ends) != len(b.ends):
                    return {}
                _c1, _c2, lo, hi = _area(shifted(b.ends, now[1], now[2]))
                if len(a.ends) == 2 and lo != hi and not (a.book or a.sheet is not None and ":" in a.sheet):
                    try:
                        out[i] = self.pair(a).after(lo, hi)
                    except Refuse:
                        return {}
        return out


def _sum_boxes(toks, placed) -> tuple:
    """SUMIF(D2:D9, "x", B2) — 더하는 범위를 첫 칸만 적었다. 실제로 더하는 칸은 찾는 범위의 크기로 정해진다.
    → (실제로 더하는 범위들의 Box, 모두 제자리에 있나). placed = {조각 번호: 그 참조의 Box}."""
    calls, out, sure, deep = [], [], True, 0
    for i, tok in enumerate(toks):
        if tok.kind in ("func", "open"):
            calls.append([_plain_name(tok.text) if tok.kind == "func" else "", 0, None])
        elif tok.kind == "close" and calls:
            calls.pop()
        elif tok.kind == "text" and calls:
            for ch in tok.text:                           # {"가","나"} 의 쉼표는 인수를 나누지 않는다
                deep += (ch == "{") - (ch == "}")
                calls[-1][1] += ch == "," and not deep
        elif tok.kind == "ref" and calls and calls[-1][0] in ("SUMIF", "AVERAGEIF"):
            box = placed.get(i)
            if calls[-1][1] == 0:
                calls[-1][2] = box
            elif calls[-1][1] == 2 and isinstance(box, Box) and isinstance(calls[-1][2], Box):
                (a, b, c, d), (e, f, g, h), rows = calls[-1][2].src, box.src, box.pair.rows
                if (b - a, d - c) == (f - e, h - g):
                    continue
                area = e, min(e + b - a, MAX_COL), g, min(g + d - c, MAX_ROW)
                sure = (sure and box.src == box.dst and calls[-1][2].src == calls[-1][2].dst
                        and (rows is None or rows.fixed(*area[2:]) and box.pair.cols.fixed(*area[:2])))
                out.append(Box(box.pair, area, area, True))
    return out, sure


def _hidden_differs(boxes, funcs) -> bool:
    return bool(funcs & _VISIBLE) and any(b.pair.hides(b.src) for b in boxes if isinstance(b, Box))


def _sideways(toks) -> bool:
    """찾는 범위가 가로 한 줄뿐인가 — 결과는 찾는 값이 없는 행에서 나온다."""
    calls, across, down = [], False, False
    for tok in toks:
        if tok.kind in ("func", "open"):
            calls.append(_plain_name(tok.text) if tok.kind == "func" else "")
        elif tok.kind == "close" and calls:
            calls.pop()
        elif tok.kind in ("ref", "table") and calls and calls[-1] in _PICK:
            if tok.kind == "table" or len(tok.ends) == 2 and tok.ends[0][3] != tok.ends[1][3] or tok.ends[0][3] is None:
                down = down or calls[-1] != "INDEX"
            elif len(tok.ends) == 2:
                across = True
    return across and not down


def _apart(toks, dr) -> bool:
    """한 조회의 범위들이 서로 다른 시트나 다른 행에서 시작하나 — INDEX(값!B3:B9, MATCH(A3, 이름!A2:A8, 0)). 결과는 찾는 값이
    없는 행에서 나온다. 조회 안의 조회도 함께 본다(안쪽의 결과를 알 수 없다)."""
    calls, seen = [], {}
    for i, tok in enumerate(toks):
        if tok.kind in ("func", "open"):
            calls.append(calls[-1] if calls and calls[-1] else i + 1 if tok.kind == "func" and _plain_name(tok.text) in _PICK else 0)
        elif tok.kind == "close" and calls:
            calls.pop()
        elif tok.kind == "ref" and len(tok.ends) == 2 and calls and calls[-1]:
            _c1, _c2, lo, hi = _area(shifted(tok.ends, dr, 0))
            if lo != hi:
                seen.setdefault(calls[-1], set()).add(((tok.sheet or "").casefold(), lo))
    return any(len(s) > 1 for s in seen.values())


def _computed(toks) -> bool:
    """찾는 값을 계산하거나(LEFT(A2,3) · B2+1), 찾는 방법을 따로 정한 조회(XLOOKUP 의 다섯째 인수부터)인가."""
    calls = []
    for tok in toks:
        inside = calls and calls[-1][0] in _PICK - {"INDEX"}
        if tok.kind in ("func", "open"):
            name = _plain_name(tok.text) if tok.kind == "func" else ""
            if inside and name not in _PICK:
                return True
            calls.append([name, 0])
        elif tok.kind == "close" and calls:
            calls.pop()
        elif tok.kind == "text" and calls:
            if calls[-1][0] in _PICK and re.search(r"[-+*/^%]", tok.text):
                return True
            calls[-1][1] += tok.text.count(",")
            if calls[-1][1] > {"XLOOKUP": 3, "XMATCH": 1}.get(calls[-1][0], 99):
                return True
    return False


def _in_order(boxes, funcs) -> list:
    """표를 보는 참조에 '행의 순서도 결과를 바꾸나 · 숨긴 행을 빼나' 를 덧붙인다."""
    order = bool(funcs - _UNORDERED - _POSITION) or "INDEX" in funcs and not funcs & {"MATCH", "XMATCH"}
    return [(*b, order, bool(funcs & _VISIBLE)) if b[0] == "table" else b for b in boxes]


def _area(ends) -> tuple:
    """참조의 끝들 → (첫 열, 끝 열, 첫 행, 끝 행)."""
    c, r = [e[1] for e in ends if e[1]], [e[3] for e in ends if e[3]]
    return min(c, default=1), max(c, default=MAX_COL), min(r, default=1), max(r, default=MAX_ROW)


def _is_base(toks, i, calls) -> bool:
    """OFFSET · INDEX 의 첫 인수인가 — 거기서 어느 칸을 볼지만 정한다. Excel 은 그 칸들을 읽지 않으므로 순환이 아니다."""
    return bool(calls) and calls[-1] in ("OFFSET", "INDEX") and toks[i - 1].kind == "func"


def areas(formula, own_sheet, base=True) -> list:
    """수식이 값을 읽는 것들 — [(시트, 첫 열, 끝 열, 첫 행, 끝 행) | ("name", 이름, 시트) | ("table", 표, 대괄호 부분)].
    외부 통합문서와 ROW() 처럼 자리만 쓰는 인수는 뺀다. base = OFFSET · INDEX 가 고르는 범위도 넣나."""
    out, calls, toks = [], [], scan(formula[0])
    for i, tok in enumerate(toks):
        if tok.kind in ("func", "open"):
            calls.append(_plain_name(tok.text) if tok.kind == "func" else calls[-1] if calls else "")
        elif tok.kind == "close" and calls:
            calls.pop()
        elif tok.kind == "ref" and not tok.book and not (calls and calls[-1] in _POSITION) and (base or not _is_base(toks, i, calls)):
            out.append((tok.sheet or own_sheet, *_area(shifted(tok.ends, *formula[1:]))))
        elif tok.kind == "name" and not tok.book:
            out.append(("name", tok.text, tok.sheet or own_sheet))
        elif tok.kind == "table":
            out.append(("table", *split_table(tok.text)))
    return out


def split_table(text) -> tuple:
    """표[열] → (표, [열])."""
    at = text.index("[")
    return text[:at], text[at:]


def this_row(spec: str) -> bool:
    return "#this row" in spec.casefold()


_COLUMN = re.compile(r"\[((?:'.|[^\[\]'])*)\]")


def table_columns(spec: str) -> list:
    """표 참조의 대괄호 부분에 든 열 이름들 — [금액] · [[#This Row],[금액]] · [[가]:[나]]."""
    inner = spec[1:-1].strip()
    names = _COLUMN.findall(inner) if inner.startswith("[") else [inner]
    return [re.sub(r"'(.)", r"\1", _col_name(n)) for n in names if n and not n.startswith("#")]
