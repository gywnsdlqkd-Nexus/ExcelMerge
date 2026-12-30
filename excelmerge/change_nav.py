"""변경 이동과 비교 결과 요약 — 2파일 · 3파일 화면이 함께 쓴다(다음/이전 변경 · 미해결 충돌 · 변경된 시트).

정차할 곳(stops)의 목록 하나로 이동과 '변경 3/18' 표시를 함께 만든다 — 따로 세면 번호가 실제 정차와 어긋난다.
요약(ChangeCounts)도 같은 단위로 센다: 한쪽에만 있는 행 · 열은 하나, 나머지는 셀마다.
"""
import bisect
from typing import NamedTuple

from PyQt5.QtCore import QThread
from PyQt5.QtWidgets import QAbstractItemView

from . import value_notes
from .colref import get_column_letter
from .worker_delivery import connect_read
from .workers import ValueNotesWorker

NEXT_SHEET_KEY, PREV_SHEET_KEY = "Alt+PgDn", "Alt+PgUp"
_SHEET_KEYS_TIP = (f"다음 변경 시트로 이동 ({NEXT_SHEET_KEY})\n"
                   f"이전 변경 시트로 이동 ({PREV_SHEET_KEY})")
_CHECKING = "다른 시트의 변경 여부를 확인하는 중입니다."


def one_sided_cols(col_meta, raws, n_cols: int) -> dict:
    """어느 파일에는 없는 열 {열: 파일별 열 번호(없으면 None)}. 위치로 맞춘 비교(col_meta 없음)는 가장 좁은 파일의
    폭 밖이 그 열이다."""
    if col_meta:
        return {c: t for c, t in enumerate(col_meta[:n_cols]) if None in t}
    widths = [max(map(len, d), default=0) for d in raws]
    if not widths or not all(widths):
        return {}                    # 빈 파일(시트) — 한쪽 행으로만 나온다
    return {c: tuple(c if c < w else None for w in widths) for c in range(min(widths), n_cols)}


def _col_mask(cols) -> int:
    return sum(1 << c for c in cols)


class ChangeCounts(NamedTuple):
    """시트 하나의 변경 — 한쪽에만 있는 행 · 열은 하나로 센다(변경 이동이 멈추는 단위와 같다)."""
    cells: int = 0
    new_rows: int = 0
    del_rows: int = 0
    new_cols: int = 0
    del_cols: int = 0

    def text(self) -> str:
        return " · ".join(f"{label} {n:,}개" for label, n in zip(
            ("수정된 셀", "새 행", "삭제된 행", "새 열", "삭제된 열"), self) if n) or "변경된 셀 없음"


def change_counts(masks, keep: int, row_meta, one_cols: dict, base: int) -> ChangeCounts:
    """base: 기준 파일의 자리(2파일 A = 0, 3파일 가운데 = 1) — 기준에 없으면 새 행 · 열, 다른 파일에 없으면 삭제."""
    one = _col_mask(one_cols)
    cells = new = gone = seen = 0
    for r, m in enumerate(masks):
        m &= keep
        if not m:
            continue
        meta = row_meta[r] if r < len(row_meta) else ()
        if None in meta:
            if meta[base] is None:
                new += 1
            else:
                gone += 1
        else:
            cells += (m & ~one).bit_count()
            seen |= m & one
    cols = [t[base] is None for c, t in one_cols.items() if seen >> c & 1]
    return ChangeCounts(cells, new, gone, sum(cols), len(cols) - sum(cols))


def change_stops(masks, keep: int, row_meta, one_cols: int, table, conf_masks=None) -> list:
    """변경 이동이 멈출 칸 [(행, 열)] — 행 우선 순서. table 에서 볼 수 있는 행만(고정 행 포함).

      · 어느 파일에 없는 행(추가 · 삭제)은 한 번 — 그 행의 첫 변경 칸.
      · 어느 파일에 없는 열도 한 번 — 그 열이 처음 나오는 칸(대개 머리글). 열 하나를 더했다고 모든 행에서
        멈추면 다른 변경을 찾을 수 없다.
      · 3파일의 충돌은 사람이 골라야 하므로 위의 둘과 상관없이 칸마다. 단 한쪽이 지운 행은 행째로만 고르므로 한 번.
    """
    out = []
    hidden, frozen = table.isRowHidden, table.frozen_rows()
    todo = one_cols & keep                       # 아직 멈추지 않은 한쪽 열
    for r, m in enumerate(masks):
        m &= keep
        if not m or (r >= frozen and hidden(r)):
            continue
        conf = conf_masks[r] & keep if conf_masks else 0
        meta = row_meta[r] if r < len(row_meta) else ()
        if None in meta:
            first = m & ~one_cols or m
            m = first & -first
            if len(meta) == 3 and meta[1] is None and None not in (meta[0], meta[2]):
                m |= conf                        # 양쪽이 같은 키로 만든 새 행 — 다르게 쓴 칸은 하나씩 고른다
        else:
            new = m & todo
            todo &= ~new
            m = (m & ~one_cols) | new | (conf & m)
        while m:
            low = m & -m
            out.append((r, low.bit_length() - 1))
            m ^= low
    return out


def step(stops: list, anchor: tuple, direction: int):
    """anchor 다음(+1) · 이전(-1) 정차의 번호. 더 없으면 None."""
    i = (bisect.bisect_right(stops, anchor) if direction > 0
         else bisect.bisect_left(stops, anchor) - 1)
    return i if 0 <= i < len(stops) else None


class ChangeNav:
    """DiffView · Diff3View 에 섞는 이동 기능과 값 외 차이의 표시.
    뷰는 _nav_tables() · _nav_data() · _notes_files() 를 준다."""

    def _init_nav(self):
        self._nav_pos = None             # 선택을 지울 때 서 있던 칸 — 준비 · 취소 · 저장 뒤 여기서 이어 간다
        self._stops = None               # 정차 목록 캐시 (열쇠, 마스크 ref, 목록) — _change_stops
        self._conf_cells = None          # 충돌 칸 캐시(〃) — _open_conflicts
        self._sheet_check = ""           # 시트 변경 판정: "" 하지 않음 · "busy" · "done" · "failed"
        self._sheet_counts: dict = {}    # 이번에 비교해 본 시트 → ChangeCounts(상태바와 같은 값)
        self._notes = None               # 지금 시트의 값 외 차이(value_notes.Found) — None 이면 아직 모른다
        self._notes_worker = None
        self._shown_notes: dict = {}     # 그중 화면에 표시하는 셀 — _sync_value_notes
        self._formula_notes: dict = {}   # 그중 '수식 포함' 으로 병합할 수 있는 셀(2파일)
        self._note_stops = None          # 그 셀의 정차 목록 캐시
        self._value_note = ""            # 값 외 차이 안내('  | …')
        self._sheet_notes: dict = {}     # 값이 같은 시트 → 다른 점의 이름들(value_notes.check_sheets)
        self._sheet_notes_worker = None
        self._composed = None            # 다시 만들 수 있는 문구 (만드는 함수, 띄운 글자) — _redraw_status

    # ── 정차 목록 ─────────────────────────────────────────────────────────────

    def _nav_key(self) -> tuple:
        return (self._key_row, tuple(sorted(self._excluded_cols)))

    def _change_stops(self) -> list:
        matrix, masks, conf, row_meta, col_meta, raws = self._nav_data()
        if not matrix:
            return []
        key, hit = self._nav_key(), self._stops
        if hit is None or hit[0] != key or hit[1] is not masks:
            stops = change_stops(masks, self._keep_mask(), row_meta,
                                 _col_mask(one_sided_cols(col_meta, raws, len(matrix[0]))),
                                 self._nav_tables()[0], conf)
            hit = self._stops = (key, masks, stops)
        return hit[2]

    def _change_counts(self) -> ChangeCounts:
        """지금 시트의 변경 요약 — 상태바와 시트 탭 툴팁이 쓴다."""
        matrix, masks, _conf, row_meta, col_meta, raws = self._nav_data()
        if not matrix:
            return ChangeCounts()
        return change_counts(masks, self._keep_mask(), row_meta,
                             one_sided_cols(col_meta, raws, len(matrix[0])), self._BASE_FILE)

    def _open_conflicts(self) -> list:
        """아직 고르지 않은 충돌 칸(3파일). 칸 목록은 한 번 만들고 결정은 물을 때마다 뺀다 — 결정은 여러 곳에서
        바뀌므로 캐시하면 낡는다(10만 칸에 약 10 ms)."""
        _m, _masks, conf, *_rest = self._nav_data()
        key, hit = self._nav_key(), self._conf_cells
        if hit is None or hit[0] != key or hit[1] is not conf:
            cells = change_stops(conf, self._keep_mask(), (), 0, self._nav_tables()[0])
            hit = self._conf_cells = (key, conf, cells)
        done = (self._staged, self._merged)
        return [x for x in hit[2] if x not in done[0] and x not in done[1]] if any(done) else hit[2]

    def _drop_stops(self):
        """매트릭스 · 필터 · 제외 열이 바뀌었다 — 다음에 이동할 때 다시 만든다."""
        self._stops = self._conf_cells = self._note_stops = None

    # ── 지금 위치 ─────────────────────────────────────────────────────────────

    def _current_anchor(self) -> tuple:
        """이동(변경 · 충돌 · 찾기)의 출발 칸 — 현재 셀, 없으면 선택을 지울 때 서 있던 칸, 그것도 없으면
        A1 부터 보라는 (0, -1).

        선택은 패널끼리 맞추지만 현재 셀은 누른 패널만 바뀐다 — 선택 안에 있는 현재 셀이 사용자가 있는 곳이다.
        여러 칸을 골랐으면 다른 패널의 옛 현재 셀도 선택 안에 들 수 있으므로 포커스가 있는 표를 먼저 본다."""
        cells, here = [], self.focusWidget()
        for t in sorted(self._nav_tables(), key=lambda t: t is not here):
            idx = t.currentIndex()
            if idx.isValid():
                if t.selectionModel().isSelected(idx):
                    return (idx.row(), idx.column())
                cells.append((idx.row(), idx.column()))
        return cells[0] if cells else (self._nav_pos or (0, -1))

    def _keep_nav_pos(self):
        """선택을 지우기 직전에 부른다 — 서 있던 칸을 기억한다."""
        pos = self._current_anchor()
        self._nav_pos = pos if pos != (0, -1) else None

    def _land_on(self, r: int, c: int):
        """모든 패널을 같은 칸으로 옮기고 화면 가운데로 스크롤한다.

        프로그램적 이동(변경점/찾기)은 주변 선택·수정자 상태와 무관하게 항상 깨끗한 단일 선택으로 착지해야
        한다 → _move_current_cell(ClearAndSelect). setCurrentIndex 는 눌린 수정자에 따라 선택을 확장/토글한다.
        고정 행(머리글)은 늘 보이므로 세로로는 스크롤하지 않고, 화면 밖의 열만 가로로 맞춘다."""
        for t in self._nav_tables():
            t._move_current_cell(r, c)
            if not t.model().is_data_cell(r, c):
                continue
            if t.isRowHidden(r):
                t.scroll_column_into_view(c)
            else:
                t.scrollTo(t.model().index(r, c), QAbstractItemView.PositionAtCenter)

    def _goto_change(self, direction: int):
        """다음(+1) · 이전(-1) 변경. 변경이 없는 시트에서는 값 외 차이가 있는 셀로 가고, 병합할 수 있는 수식 차이
        (_formula_notes)는 변경과 함께 차례로 들른다."""
        stops, notes = self._change_stops(), self._nav_notes()
        if not notes:
            self._goto_stop(stops, direction, "변경 셀", "변경", "변경된 셀이 없습니다.")
            return
        what, label = ("변경 셀", "변경") if stops else ("값 외 차이", "값 외 차이")
        if self._note_stops is None:
            self._note_stops = sorted({*stops, *value_notes.note_stops(notes)})
        stops = self._note_stops

        def text(i):
            note = notes.get(stops[i])
            return (value_notes.stop_text(note, i + 1, len(stops), self._FILE_NAMES, label) if note
                    else f"{label} {i + 1}/{len(stops)}")
        self._goto_stop(stops, direction, what, label, "", text)

    def _goto_stop(self, stops: list, direction: int, what: str, label: str, none_text: str, text=None):
        """text(번호) 를 주면 'label 3/18' 대신 그 문구를 쓴다."""
        tail = "" if label == "미해결 충돌" else self._more_sheets_note()
        if not stops:
            self.status.showMessage(none_text + tail)
            return
        i = step(stops, self._current_anchor(), direction)
        if i is None:
            self.status.showMessage(f"마지막 {what}입니다.{tail}" if direction > 0 else f"첫 {what}입니다.")
            return
        self._land_on(*stops[i])
        # 이동 후 표에 키보드 포커스를 줘 방향키로 이어서 탐색할 수 있게 한다
        self._nav_tables()[0].setFocus()
        last = tail if i == len(stops) - 1 else ""
        self.status.showMessage((text(i) if text else f"{label} {i + 1}/{len(stops)}") + last)

    # ── 값 외 차이 ────────────────────────────────────────────────────────────
    # 알리기만 한다: 셀 색 · 툴팁 · 상태바. 변경 수 · 병합 · 저장에는 들어가지 않는다.

    _merged_cells = frozenset()          # 병합해 값이 같아진 셀(2파일) — 3파일은 병합한 셀도 변경으로 남는다

    def _start_value_notes(self):
        """비교 결과가 화면에 뜬 뒤 그 시트의 값 외 차이를 뒤에서 확인한다."""
        paths, stats = self._notes_files()
        if not paths or not stats or not all(paths):
            return
        matrix, _masks, _conf, row_meta, col_meta, tables = self._nav_data()
        args = (paths, self._current_sheet, tables, matrix, row_meta, col_meta, self._key_row, self._BASE_FILE)
        w = ValueNotesWorker(lambda stop: value_notes.check(*args, stop), dict(zip(paths, stats)))
        connect_read(self, w, lambda: self._notes_worker is w, self._on_value_notes)
        self._notes_worker = w
        w.start(QThread.LowestPriority)

    def _on_value_notes(self, found):
        self._notes_worker = None
        if found is None:
            return
        self._notes = found
        self._sync_value_notes()
        if self._nav_notes():
            self._apply_diff_filter()
        self._redraw_status()

    def _drop_value_notes(self):
        """표를 비우거나 다시 비교한다 — 도는 확인을 멈추고 표시를 지운다."""
        if self._notes_worker is not None:
            self._notes_worker.requestInterruption()
        self._notes = self._notes_worker = self._note_stops = None
        self._sync_value_notes()

    def _sync_value_notes(self):
        """색 · 툴팁 · 상태바 글자를 지금 제외한 열과 병합한 셀에 맞춘다 — 둘은 표시하지 않는다."""
        found, shown, note = self._notes, {}, ""
        if found is not None:
            shown = found.cells
            if self._excluded_cols or self._merged_cells:
                shown = {p: n for p, n in shown.items()
                         if p[1] not in self._excluded_cols and p not in self._merged_cells}
            sides = [n for i, n in enumerate(self._FILE_NAMES) if i != self._BASE_FILE]
            summary = value_notes.summary_text(*value_notes.count(shown), found.moved, found.sheet_order,
                                               found.macros, sides if len(sides) > 1 else None)
            note = "".join(f"  | {t}" for t in (found.skipped, summary) if t)
        self._shown_notes, self._value_note = shown, note
        for t in self._nav_tables():
            t.model().set_noted(shown, self._FILE_NAMES)

    def _start_sheet_notes(self, changed):
        """시트의 변경 여부를 판정한 뒤, 값이 같은 시트에 값 외 차이가 있는지 이어서 확인한다."""
        paths, names = tuple(self._notes_files()[0] or ()), [n for n in self._sheet_names if n not in changed]
        if not paths or not all(paths) or not names:
            return
        w = ValueNotesWorker(lambda stop: value_notes.check_sheets(paths, names, changed, self._BASE_FILE, stop), {})
        connect_read(self, w, lambda: self._sheet_notes_worker is w, self._on_sheet_notes)
        self._sheet_notes_worker = w
        w.start(QThread.LowestPriority)

    def _on_sheet_notes(self, found):
        self._sheet_notes_worker = None
        self._sheet_notes = found or {}
        self.sheet_tabs.set_noted_indices(i for i, n in enumerate(self._sheet_names) if n in self._sheet_notes)
        self._sync_sheet_tips()

    def _drop_sheet_notes(self):
        """파일이나 시트 목록이 바뀐다 — 도는 확인을 멈추고 탭의 표시를 지운다."""
        if self._sheet_notes_worker is not None:
            self._sheet_notes_worker.requestInterruption()
        self._sheet_notes_worker, self._sheet_notes = None, {}
        self.sheet_tabs.set_noted_indices(())

    def _nav_notes(self) -> dict:
        """이동과 '변경점만 보기' 가 변경처럼 다루는 값 외 차이 — 변경이 하나라도 있는 시트에서는 병합할 수 있는 것만."""
        keep = self._keep_mask()
        return self._formula_notes if any(m & keep for m in self._nav_data()[1]) else self._shown_notes

    def _note_rows(self) -> set:
        return {r for r, _c in self._nav_notes()}

    # ── 상태바 ────────────────────────────────────────────────────────────────

    def _size_note(self) -> str:
        matrix = self._nav_data()[0]
        return f"  | {len(matrix):,}행 × {len(matrix[0]) if matrix else 0:,}열"

    def _excluded_cols_label(self) -> str:
        """'  | 비교 제외 열: C, D' — 제외가 없으면 빈 문자열. 변경이 줄어 보이는 까닭이라 함께 적는다."""
        letters = ", ".join(get_column_letter(c + 1) for c in sorted(self._excluded_cols))
        return f"  | 비교 제외 열: {letters}" if letters else ""

    def _show_composed(self, compose):
        """뒤에서 확인하는 내용(수식 위치 · 값 외 차이)이 늦게 오면 고쳐 쓸 문구를 띄운다."""
        text = compose()
        self._composed = (compose, text)
        self.status.showMessage(text)

    def _redraw_status(self):
        """늦게 온 내용을 떠 있는 문구에 넣는다. 그 사이 다른 안내가 떴으면 덮지 않는다."""
        if self._composed and self.status.currentMessage() == self._composed[1]:
            self._show_composed(self._composed[0])

    # ── 시트 ──────────────────────────────────────────────────────────────────

    def _next_changed_sheet(self, direction: int):
        """지금 시트 다음(+1) · 이전(-1)의 변경된 시트 번호. 없으면 None.
        비교해 보니 변경이 남지 않은 시트(병합했거나 그 열을 제외함)는 건너뛴다. 열어 보지 않은 시트는 들른다."""
        here = self._sheet_names.index(self._current_sheet) if self._current_sheet in self._sheet_names else -1
        found = [i for i in self.sheet_tabs.changed_indices()
                 if any(self._sheet_counts.get(self._sheet_names[i], (1,)))
                 and (i > here if direction > 0 else i < here)]
        if not found:
            return None
        return min(found) if direction > 0 else max(found)

    def _more_sheets_note(self) -> str:
        """시트의 마지막 변경에 섰을 때 붙일 말 — 다음에 볼 시트와 가는 키."""
        if self._sheet_check == "busy":
            return f"  | {_CHECKING}"
        i = self._next_changed_sheet(+1) if self._sheet_check == "done" else None
        return "" if i is None else f"  | 다음 변경 시트: {self._sheet_names[i]} ({NEXT_SHEET_KEY})"

    def _goto_changed_sheet(self, direction: int):
        if self._sheet_check == "busy":
            self.status.showMessage(f"{_CHECKING} 잠시 후 다시 시도하세요.")
        elif self._sheet_check == "failed":
            self.status.showMessage("다른 시트의 변경 여부를 확인하지 못했습니다. 새로고침(F5)하세요.")
        else:
            i = self._next_changed_sheet(direction) if self._sheet_check == "done" else None
            if i is None:
                self.status.showMessage(f"{'다음' if direction > 0 else '이전'} 변경 시트가 없습니다.")
            else:
                self.sheet_tabs.setCurrentIndex(i)

    def _set_sheet_check(self, state: str):
        self._sheet_check = state
        self._sync_sheet_tips()

    def _note_sheet_count(self):
        """지금 시트의 변경 요약을 탭 툴팁에 — 상태바와 같은 함수로 센다."""
        name = self._current_sheet
        if name in self._sheet_names:
            self._sheet_counts[name] = self._change_counts()
            self._sync_sheet_tips([self._sheet_names.index(name)])

    def _drop_sheet_count(self, name):
        """떠난 시트를 다시 열면 다르게 비교된다 — 옛 수를 적거나 그 수로 시트를 건너뛰지 않는다."""
        if self._sheet_counts.pop(name, None) is not None and name in self._sheet_names:
            self._sync_sheet_tips([self._sheet_names.index(name)])

    def _sync_sheet_tips(self, indices=None):
        """탭 툴팁 — 변경 요약과 시트 이동 단축키.

        시트 판정은 '다른가' 만 안다. 정확한 수는 그 시트의 키 · 열 맞춤 · 제외 열로 비교해야 나오므로(시트마다
        다시 읽고 비교 — 시트 30개에서 판정의 두 배 가까이 걸린다) 열어 본 시트만 적는다. 탭 글자에는 붙이지
        않는다: 열 때마다 탭 폭이 달라져 누르려던 탭이 밀린다."""
        changed = self.sheet_tabs.changed_indices()
        for i in range(self.sheet_tabs.count()) if indices is None else indices:
            n = self._sheet_counts.get(self._sheet_names[i])
            if n is not None:
                head = n.text() + "\n"
            elif i in changed:
                head = "변경된 시트입니다. 시트를 열면 변경 개수를 표시합니다.\n"
            else:
                head = ""
            notes = self._sheet_notes.get(self._sheet_names[i])
            if notes:
                head += f"값 외 차이: {' · '.join(notes)}\n"
            self.sheet_tabs.setTabToolTip(i, head + _SHEET_KEYS_TIP)
