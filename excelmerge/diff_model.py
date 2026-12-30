"""DiffTableModel — diff_matrix/staged/merged 상태를 그대로 참조해 O(1)로
표시 텍스트·색상을 파생하는 QAbstractTableModel.

기존 QTableWidget populate()의 셀 아이템 생성 로직(텍스트/배경 우선순위)을
role 계산으로 옮긴 것으로, populate는 begin/endResetModel 한 번으로 끝난다.
상태 객체(dict/set)는 MainWindow가 소유·변형하며, 변형 후 notify_* 계열을
호출해 최소 범위 dataChanged만 발생시킨다.
"""
import difflib

from PyQt5.QtCore import Qt, QAbstractTableModel, QModelIndex
from .colref import get_column_letter

from .theme import (
    DIFF_COLORS, EXCLUDED_CELL_BG, CELL_FORMULA_FG, ui_font,
    key_header_icon, exclude_header_icon,
    HEADER_KEY_BG, HEADER_EXCL_BG, HEADER_NORMAL_BG, HEADER_ONESIDE_BG,
    HEADER_FG, HEADER_EXCL_FG,
)
from .value_notes import cell_tip
from .diff_engine import key_cols
from .constants import (
    STATUS_SAME, STATUS_ADDED, STATUS_MODIFIED,
    MODE_EMPTY, MODE_DIFF, MODE_PREVIEW, DIR_A2B, DIR_B2A,
)

EXTRA_ROWS = 20   # 데이터 끝에 추가할 빈 행 수
EXTRA_COLS = 5    # 데이터 끝에 추가할 빈 열 수

_ALIGN = int(Qt.AlignVCenter | Qt.AlignLeft)   # PyQt5: int 캐스팅 필수


# char-diff 대상 최대 길이(own+other 합). 초과 시 char-diff를 건너뛴다 —
# SequenceMatcher(autojunk=False)는 O(n·m)라 긴 값(대용량 JSON 셀 등)에서 paint 중 UI가 멈춘다.
# 초과 시 []를 반환하면 델리게이트가 fast-path(super().paint())로 빠져 QTextDocument 레이아웃 비용도 없다.
_CHAR_DIFF_MAX = 4000


def _char_diff_ranges(own: str, other: str) -> list:
    """own 문자열에서 other와 다른 [start, end) 구간 목록.
    SequenceMatcher의 replace/delete 구간(own측 i1:i2)만 수집 —
    insert(other에만 있는 부분)는 own에 표시할 구간이 없으므로 반대쪽에서 강조된다.
    너무 긴 값은 char-diff를 생략(성능) — 셀 강조 없이 값만 표시된다."""
    if len(own) + len(other) > _CHAR_DIFF_MAX:
        return []
    ranges = []
    sm = difflib.SequenceMatcher(None, own, other, autojunk=False)
    for tag, i1, i2, _j1, _j2 in sm.get_opcodes():
        if tag in ("replace", "delete") and i1 < i2:
            ranges.append((i1, i2))
    return ranges


class DiffTableModel(QAbstractTableModel):
    def __init__(self, side: str, parent=None):
        super().__init__(parent)
        self.side = side                     # 'a' | 'b'
        self._mode = MODE_EMPTY                 # 'empty' | 'diff' | 'preview'
        self._row_count = 0   # rowCount() 가 그대로 반환 — _sync_counts 가 갱신
        self._col_count = 0
        self._diff_matrix: list = []
        self._row_meta: list = []
        self._col_meta: list = []   # [(a_col, b_col)] — 빈 리스트면 위치 기준
        self._staged: dict = {}
        self._merged: set = set()
        self._excluded: set = set()
        self._preview: list = []
        # 이 side의 '수식 셀' 원본 좌표 집합 {(row0, col0)}. 지연 로딩되며
        # 비면(로드 전/json·uasset) 모든 셀을 비수식으로 취급한다.
        self._formula_flags: set = set()
        self._noted: dict = {}               # 값 외 차이 셀 — set_noted
        self._note_names: tuple = ()
        self._formula_only = frozenset()     # 값은 같고 수식만 다른, 병합할 수 있는 셀 — set_formula_only
        self._key_cols: tuple = (0,)         # 키 열(화면 열) — 행 순서로 비교하면 ()
        self._key_row: int = 0
        self._data_rows: int = 0
        self._data_cols: int = 0
        # (r,c) -> _char_diff_ranges 결과 메모이즈. 순수 SequenceMatcher(own,other) 결과만
        # 담고 own/other는 리셋 없이는 안 바뀌므로 안전. 리셋 경로에서만 무효화한다.
        # (staged/merged 게이팅은 diff_char_ranges가 조회 전에 재평가 → 스테일 없음)
        self._char_range_cache: dict = {}
        # col/row 에 값이 하나라도 있는지 메모이즈 — Ctrl(+Shift)+방향키 블록 점프가
        # 열/행을 훑으며 판정을 반복 호출해 전체 스캔이 누적되던 것을 없앤다.
        # 무효화: 리셋 3경로 + notify_cells(저장 확정 시 diff_matrix 가 제자리 변형됨).
        self._col_values_cache: dict = {}
        self._row_values_cache: dict = {}

    def _clear_value_caches(self):
        self._col_values_cache.clear()
        self._row_values_cache.clear()

    # ── 모드 전환 (전부 모델 리셋) ────────────────────────────────────────────
    def set_diff_data(self, diff_matrix: list, row_meta: list,
                      staged: dict, merged: set, excluded_cols: set,
                      col_meta: list = None):
        self.beginResetModel()
        self._char_range_cache.clear()
        self._clear_value_caches()
        self._mode = MODE_DIFF
        self._diff_matrix = diff_matrix
        self._row_meta = row_meta or []
        self._col_meta = col_meta or []
        self._staged = staged
        self._merged = merged
        self._excluded = excluded_cols
        self._preview = []
        self._formula_flags = []   # 새 비교 — 수식 플래그는 지연 로딩으로 다시 채운다
        self._noted, self._formula_only = {}, frozenset()
        self._data_rows = len(diff_matrix)
        self._data_cols = len(diff_matrix[0]) if diff_matrix else 0
        self._sync_counts()
        self.endResetModel()

    def set_preview_data(self, data: list):
        self.beginResetModel()
        self._char_range_cache.clear()
        self._clear_value_caches()
        self._mode = MODE_PREVIEW
        self._preview = data
        self._diff_matrix = []
        self._row_meta = []
        self._col_meta = []
        self._formula_flags = []
        self._noted, self._formula_only = {}, frozenset()
        self._data_rows = len(data)
        self._data_cols = max((len(r) for r in data), default=0)
        self._sync_counts()
        self.endResetModel()

    def set_formula_flags(self, flags: list):
        """수식 여부 매트릭스를 지연 세팅(백그라운드 로딩 완료 시).
        is_formula가 live로 참조하므로 리셋 없이 교체만 하고, 그리드 전체를 다시 칠한다."""
        self._formula_flags = flags or []
        self._repaint()

    def set_noted(self, notes: dict, names: tuple):
        """값 외 차이 셀 {(r, c): value_notes.Note} — 배경색과 툴팁에만 쓴다. names 는 툴팁에 적을 파일 이름들."""
        if notes is not self._noted:
            self._noted, self._note_names = notes, names
            self._repaint()

    def set_formula_only(self, cells):
        """'수식 포함' 이 켜져 있을 때 값이 같아도 병합할 수 있는 셀. 꺼져 있으면 비어 있다."""
        self._formula_only = cells

    def _repaint(self):
        if self._data_rows and self._data_cols:
            # 역할 지정 없이(전체) 방출 — 델리게이트가 is_formula로 파랑/기본을 다시 칠한다.
            self.dataChanged.emit(
                self.index(0, 0),
                self.index(self._data_rows - 1, self._data_cols - 1))

    def clear(self):
        self.beginResetModel()
        self._char_range_cache.clear()
        self._clear_value_caches()
        self._mode = MODE_EMPTY
        self._diff_matrix = []
        self._row_meta = []
        self._col_meta = []
        self._preview = []
        self._formula_flags = []
        self._noted, self._formula_only = {}, frozenset()
        self._data_rows = 0
        self._data_cols = 0
        self._sync_counts()
        self.endResetModel()

    # ── 부분 갱신 — 상태는 이미 MainWindow가 변형한 뒤 호출된다 ───────────────
    def notify_cells(self, cells):
        """변경된 (r, c) 집합을 행별 col-span으로 병합해 dataChanged 방출."""
        if not cells:
            return
        # 저장 확정 경로는 모델 리셋 없이 diff_matrix 셀을 제자리 변형(a/b 값이 서로
        # 복사됨)하므로 값 유무 판정이 뒤집힐 수 있다 → 보수적으로 전체 무효화.
        self._clear_value_caches()
        by_row: dict[int, list[int]] = {}
        for (r, c) in cells:
            if 0 <= r < self._data_rows and 0 <= c < self._data_cols:
                by_row.setdefault(r, []).append(c)
        roles = [Qt.DisplayRole, Qt.BackgroundRole]
        if len(by_row) > 200:
            # 대량 변경은 단일 bounding rect가 더 저렴
            rows = sorted(by_row)
            cols = [c for cs in by_row.values() for c in cs]
            self.dataChanged.emit(
                self.index(rows[0], min(cols)), self.index(rows[-1], max(cols)), roles)
            return
        for r, cs in by_row.items():
            self.dataChanged.emit(
                self.index(r, min(cs)), self.index(r, max(cs)), roles)

    def notify_columns(self, cols):
        """열 전체 갱신 (제외 토글 등) + 가로 헤더 갱신.

        dataChanged 는 **연속 열 구간마다 한 번**만 방출한다 — notify_cells 가 대량
        변경을 단일 bounding rect 로 접는 것과 같은 취지다.
        실측 기여는 작다(6,328행 x 71열, 열 3개 제외 ON+OFF 46.5ms -> 43.3ms, 약 7%).
        cProfile 은 emit 비용을 훨씬 크게 보여줬지만 프로파일러 오버헤드였다.
        제외 열이 늘수록 이득이 커지고 손해는 없어 유지한다.
        헤더 갱신은 열 수만큼이라 저렴해 접지 않는다(아이콘/색 갱신 누락 방지)."""
        roles = [Qt.DisplayRole, Qt.BackgroundRole]
        last_row = max(0, self._data_rows - 1)
        start = prev = None
        for c in sorted(c for c in cols if 0 <= c < self._data_cols):
            if prev is not None and c == prev + 1:
                prev = c
                continue
            if start is not None:
                self.dataChanged.emit(
                    self.index(0, start), self.index(last_row, prev), roles)
            start = prev = c
        if start is not None:
            self.dataChanged.emit(
                self.index(0, start), self.index(last_row, prev), roles)
        for c in cols:
            if 0 <= c < self.columnCount():
                self.headerDataChanged.emit(Qt.Horizontal, c, c)

    def set_key_col(self, col: int):
        self.set_key_cols(key_cols(col))

    def set_key_cols(self, cols):
        """키 열을 바꾸고, 키에서 빠진 열과 든 열의 머리글을 함께 다시 그린다."""
        old, self._key_cols = self._key_cols, tuple(cols)
        for c in sorted({*old, *self._key_cols}):
            if 0 <= c < self.columnCount():
                self.headerDataChanged.emit(Qt.Horizontal, c, c)

    def set_key_row(self, row: int):
        old = self._key_row
        self._key_row = row
        for r in (old, row):
            if 0 <= r < self.rowCount():
                self.headerDataChanged.emit(Qt.Vertical, r, r)

    def set_excluded_cols(self, cols: set):
        changed = self._excluded ^ set(cols)
        self._excluded = set(cols)
        self.notify_columns(sorted(changed))

    # ── 조회 API — 기존 item()/색상 스니핑 호출부의 대체 ──────────────────────
    @property
    def data_rows(self) -> int:
        return self._data_rows

    @property
    def data_cols(self) -> int:
        return self._data_cols

    def _sync_counts(self) -> None:
        """rowCount/columnCount 가 그대로 반환할 값을 갱신한다 — 상태가 바뀔 때만 호출.
        (모드/데이터 크기가 바뀌는 지점: set_diff_data / set_preview_data / clear)"""
        empty = self._mode == MODE_EMPTY
        self._row_count = 0 if empty else self._data_rows + EXTRA_ROWS
        self._col_count = 0 if empty else self._data_cols + EXTRA_COLS

    def is_data_cell(self, r: int, c: int) -> bool:
        return 0 <= r < self._data_rows and 0 <= c < self._data_cols

    def orig_row(self, r: int) -> int | None:
        """display 행 r 의 원본 파일 행 번호(0-based). A 우선, 없으면 B, 둘 다 없거나
        범위 밖이면 None. 키 행 지정 시 display→원본 매핑에 쓴다."""
        if 0 <= r < len(self._row_meta):
            a_idx, b_idx = self._row_meta[r]
            return a_idx if a_idx is not None else b_idx
        return None

    def col_has_values(self, c: int) -> bool:
        """열에 값이 하나라도 있는지 (A/B 어느 쪽이든).
        엑셀 유령 셀(서식만 있고 값 없음) 열과 여분 열은 False —
        헤더 단위 Ctrl+Shift 점프의 빈/값 판정에 쓴다.

        점프 1회가 열들을 훑으며 반복 호출하므로 결과를 메모이즈한다(열당 O(R) → 1회)."""
        hit = self._col_values_cache.get(c)
        if hit is not None:
            return hit
        self._col_values_cache[c] = res = self._compute_col_has_values(c)
        return res

    def _compute_col_has_values(self, c: int) -> bool:
        if self._mode == MODE_DIFF:
            for row in self._diff_matrix:
                if c < len(row) and (row[c][1] != "" or row[c][2] != ""):
                    return True
            return False
        if self._mode == MODE_PREVIEW:
            for row in self._preview:
                if c < len(row) and row[c] != "":
                    return True
        return False

    def row_has_values(self, r: int) -> bool:
        """행에 값이 하나라도 있는지 (A/B 어느 쪽이든). col_has_values 와 동일하게 메모이즈."""
        hit = self._row_values_cache.get(r)
        if hit is not None:
            return hit
        self._row_values_cache[r] = res = self._compute_row_has_values(r)
        return res

    def _compute_row_has_values(self, r: int) -> bool:
        if not (0 <= r < self._data_rows):
            return False
        if self._mode == MODE_DIFF:
            return any(a != "" or b != "" for (_, a, b) in self._diff_matrix[r])
        if self._mode == MODE_PREVIEW:
            return any(v != "" for v in self._preview[r])
        return False

    def display_text(self, r: int, c: int) -> str:
        if not self.is_data_cell(r, c):
            return ""
        if self._mode == MODE_PREVIEW:
            row = self._preview[r]
            return row[c] if c < len(row) else ""
        _, a_val, b_val = self._diff_matrix[r][c]
        direction = self._staged.get((r, c))
        if direction == DIR_A2B:
            return a_val
        if direction == DIR_B2A:
            return b_val
        return a_val if self.side == "a" else b_val

    def cell_kind(self, r: int, c: int) -> str:
        """'changed' | 'staged' | 'merged' | 'same' — **병합 자격** 판정.
        우선순위: merged > staged > status.

        ★ 배경색(data/BackgroundRole)과 의도적으로 갈라진다. 여기서는 '변경 검사에서
        제외'한 열도 실제 status 를 그대로 보고한다 — 제외 열 헤더/셀 우클릭에서도
        병합 준비 메뉴가 떠야 하기 때문(제외는 표시·집계 전용이고 병합은 명시적 지시).
        반면 배경색은 준비/완료가 아닌 제외 셀을 계속 회색으로 둔다(제외 열이 노랗게
        물들면 제외 기능의 의미가 없어진다).
        '수식 포함' 이면 수식만 다른 셀도 병합할 수 있어 'changed' 다(_formula_only)."""
        if self._mode != MODE_DIFF or not self.is_data_cell(r, c):
            return STATUS_SAME
        if (r, c) in self._merged:
            return "merged"
        if (r, c) in self._staged:
            return "staged"
        status = self._diff_matrix[r][c][0]
        return ("changed" if status in (STATUS_ADDED, STATUS_MODIFIED) or (r, c) in self._formula_only
                else STATUS_SAME)

    def _formula_orig_row(self, r: int):
        """이 side에서 (표시) 행 r에 대응하는 원본(수식 플래그 매트릭스) 행 인덱스.
        diff 모드는 row_meta[side]로, preview는 그대로. 대응 없음이면 None."""
        if self._mode == MODE_DIFF:
            side_idx = 0 if self.side == "a" else 1
            try:
                return self._row_meta[r][side_idx]
            except (IndexError, TypeError):
                return r
        return r   # preview — 표시 행 == 원본 행

    def is_formula(self, r: int, c: int) -> bool:
        """이 side의 (표시) 셀 값이 원본에서 수식으로 계산된 값인지.
        _formula_flags는 원본 좌표 {(row0, col0)} 집합. 표시되는 값이 이 side의 값일 때만
        의미가 있으므로, 병합 준비/완료로 반대 side 값을 보여주는 셀은 제외한다."""
        if not self._formula_flags or not self.is_data_cell(r, c):
            return False
        if self._mode == MODE_DIFF and (
                (r, c) in self._merged or (r, c) in self._staged):
            return False
        orig, col = self._formula_orig_row(r), self.own_col(c)
        return orig is not None and col is not None and (orig, col) in self._formula_flags

    def staged_coords(self):
        """병합 준비(staged) 셀 좌표 {(r, c)} 뷰 — 보통 소수.
        대량 선택에서 'staged 셀 포함 여부'를 전 셀 순회 없이 O(#staged)로 판정하는 데 쓴다."""
        return self._staged.keys()

    def diff_char_ranges(self, r: int, c: int) -> list:
        """이 side 표시 값에서 반대 side와 다른 [start,end) 문자 구간.
        '값이 서로 다른' modified 셀에서만 산출 — same/added(한쪽만)/staged/merged/
        제외열/preview/여분 셀은 []( 강조 없음). 그리드 델리게이트·셀값란 공통 소스."""
        if self._mode != MODE_DIFF or not self.is_data_cell(r, c):
            return []
        if c in self._excluded or (r, c) in self._merged or (r, c) in self._staged:
            return []
        status, a_val, b_val = self._diff_matrix[r][c]
        if status != STATUS_MODIFIED or a_val == b_val:
            return []
        cached = self._char_range_cache.get((r, c))
        if cached is None:   # []도 유효한 결과 → is None 센티넬로 미계산과 구분
            own, other = (a_val, b_val) if self.side == "a" else (b_val, a_val)
            cached = _char_diff_ranges(own, other)
            self._char_range_cache[(r, c)] = cached
        return cached

    def is_added_placeholder(self, r: int, c: int) -> bool:
        """이 side가 '신규(added)' 셀의 빈 쪽인지 — 반대 side에만 값이 있는 칸.
        그리드 델리게이트가 이 칸에 대각선 해치를 그려 매칭을 표시한다."""
        if self._mode != MODE_DIFF or not self.is_data_cell(r, c):
            return False
        if c in self._excluded or (r, c) in self._merged or (r, c) in self._staged:
            return False
        status, a_val, b_val = self._diff_matrix[r][c]
        if status != STATUS_ADDED:
            return False
        own = a_val if self.side == "a" else b_val
        return own == ""

    # ── Qt 오버라이드 ─────────────────────────────────────────────────────────
    # rowCount/columnCount 는 Qt 가 **선택 한 번에 20만 회** 부르는 초핫패스다
    # (실측: Ctrl+A 974ms 중 파이썬 모델 콜백이 37%). 그래서 문자열 비교·덧셈 없이
    # 미리 계산해 둔 정수를 그대로 돌려준다(_sync_counts 가 상태 변경 시 1회 갱신).
    def rowCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else self._row_count

    def columnCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else self._col_count

    # flags() 는 오버라이드하지 않는다 — QAbstractTableModel 기본값이 이미
    # ItemIsSelectable|ItemIsEnabled 이고(+ItemIsDropEnabled), 이 뷰는 드래그앤드롭이
    # 꺼져 있어(acceptDrops/dragDropMode 모두 off) 그 플래그가 아무 일도 하지 않는다.
    # 파이썬 오버라이드를 두면 같은 핫패스에서 20만 회가 파이썬으로 넘어온다.

    def data(self, index, role=Qt.DisplayRole):
        if not index.isValid():
            return None
        r, c = index.row(), index.column()
        if role in (Qt.DisplayRole, Qt.EditRole):
            text = self.display_text(r, c)
            # 오류 칸의 글자(ErrorText)는 str 하위 클래스라 Qt 가 글자로 받지 않는다 — 보통 글자로 넘긴다
            return str(text) if text != "" else None
        if role == Qt.BackgroundRole:
            if self._mode != MODE_DIFF or not self.is_data_cell(r, c):
                return None   # 기본(흰색) — 기존 아이템 없는 여분 셀과 동일
            # 병합 준비/완료가 제외보다 우선 — 제외 열도 병합 대상이므로, 준비된 셀은
            # 회색(제외)이 아니라 준비/완료 색으로 보여야 상태를 확인할 수 있다.
            if (r, c) in self._merged:
                return DIFF_COLORS["merged"]
            if (r, c) in self._staged:
                return DIFF_COLORS["staged"]
            if c in self._excluded:
                return EXCLUDED_CELL_BG   # 그 외 제외 열은 회색 배경으로 구분
            status, a_val, b_val = self._diff_matrix[r][c]
            if status == STATUS_ADDED:
                # 신규(연초록)는 값이 실제로 있는 쪽 패널에만 표시.
                # A에만 값 → A패널만 초록, B에만 값 → B패널만 초록. 빈 쪽은 흰색.
                own_val = a_val if self.side == "a" else b_val
                return DIFF_COLORS[STATUS_ADDED] if own_val != "" else DIFF_COLORS[STATUS_SAME]
            if (r, c) in self._noted:
                return DIFF_COLORS["noted"]
            return DIFF_COLORS[status]
        if role == Qt.ToolTipRole:
            note = self._noted.get((r, c))
            return note and cell_tip(note, self._note_names, (r, c) in self._formula_only)
        if role == Qt.ForegroundRole:
            # 수식으로 계산된 값 셀은 파랑 폰트로 구분(기본 델리게이트가 비선택 셀에 적용).
            # 변경 문자 구간의 빨강은 델리게이트(diff_char_ranges 경로)가 별도로 덮어쓴다.
            return CELL_FORMULA_FG if self.is_formula(r, c) else None
        if role == Qt.TextAlignmentRole:
            return _ALIGN
        return None

    def own_col(self, section: int):
        """이 패널(side) 기준의 원본 열 번호. 그 파일에 없는 열이면 None.

        열을 헤더 이름으로 맞추면 화면 열 번호는 더 이상 파일 열 번호가 아니다. 세로
        헤더가 row_meta 로 side 별 원본 행 번호를 보여 주는 것과 같은 규칙을 가로에도
        적용한다. col_meta 가 없으면(위치 기준) 화면 번호가 곧 파일 번호다.
        """
        if not self._col_meta:
            return section
        if 0 <= section < len(self._col_meta):
            return self._col_meta[section][0 if self.side == "a" else 1]
        return None

    def one_sided_col(self, section: int) -> bool:
        """한쪽 파일에만 있는 열인가 — 헤더를 연초록으로 알린다(신규 행과 같은 뜻)."""
        if not self._col_meta or not (0 <= section < len(self._col_meta)):
            return False
        a_col, b_col = self._col_meta[section]
        return a_col is None or b_col is None

    def headerData(self, section, orientation, role=Qt.DisplayRole):
        if orientation == Qt.Horizontal:
            own = self.own_col(section)
            col_letter = get_column_letter(own + 1) if own is not None else "-"
            # 미리보기/빈 상태: 기존과 동일하게 색·아이콘 없는 순수 라벨
            if self._mode != MODE_DIFF:
                return col_letter if role == Qt.DisplayRole else None
            if role == Qt.DisplayRole:
                # 아이콘(DecorationRole)으로 표시하므로 텍스트는 열 문자만.
                return col_letter
            if role == Qt.DecorationRole:
                if section in self._key_cols:
                    return key_header_icon()
                if section in self._excluded:
                    return exclude_header_icon()
                return None
            if role == Qt.BackgroundRole:
                if section in self._key_cols:
                    return HEADER_KEY_BG
                if section in self._excluded:
                    return HEADER_EXCL_BG
                if self.one_sided_col(section):
                    return HEADER_ONESIDE_BG
                return HEADER_NORMAL_BG
            if role == Qt.ToolTipRole:
                if self.one_sided_col(section):
                    return ("이 열은 한쪽 파일에만 있습니다. 반대쪽 파일에는 "
                            "같은 이름의 열이 없습니다.")
                return None
            if role == Qt.ForegroundRole:
                return HEADER_EXCL_FG if (section in self._excluded
                                     and section not in self._key_cols) else HEADER_FG
            if role == Qt.FontRole:
                return ui_font(9, bold=(section in self._key_cols))
            return None
        # 세로 헤더 — 키 행(헤더 행)이면 아이콘/노랑 배경/볼드(가로 키 열과 대칭)
        if (self._mode == MODE_DIFF and self._row_meta
                and section < self._data_rows and section == self._key_row):
            if role == Qt.DecorationRole:
                return key_header_icon()
            if role == Qt.BackgroundRole:
                return HEADER_KEY_BG
            if role == Qt.FontRole:
                return ui_font(9, bold=True)
        if role != Qt.DisplayRole:
            return None
        if self._mode == MODE_DIFF and self._row_meta:
            if section < self._data_rows:
                if section < len(self._row_meta):
                    side_idx = 0 if self.side == "a" else 1
                    orig = self._row_meta[section][side_idx]
                    return str(orig + 1) if orig is not None else "-"
                return "-"
            return str(section + 1)
        return str(section + 1)
