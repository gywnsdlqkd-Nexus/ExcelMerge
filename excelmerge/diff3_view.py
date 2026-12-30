"""3파일 비교 뷰 — 왼쪽 · 가운데(기준) · 오른쪽. WinMerge · P4V 의 3-way 병합.

가운데 = 공통 기준(base). 양옆 = 그 기준에서 갈라진 두 버전(P4V 병합이면 왼쪽 theirs, 오른쪽
yours). 병합 결과는 가운데에 쓴다 — 결과 파일(P4V 의 %r)을 따로 받았으면 그 파일에 쓰고
가운데 원본은 건드리지 않는다.

**2파일 화면(DiffView)과 코드를 나누지 않는다.** 셀·행·열 대응이 3원소라 2파일 경로에 섞으면
조용히 틀린 값이 나온다(diff3_engine 머리말). 표·틀 고정·미니맵·경로칸 같은 부품만 같이 쓴다.

저장 규칙 — **결과 = 가운데 원본 + 지금까지의 모든 결정.**
  · 가운데 원본은 처음 열 때 이 화면 전용 임시 폴더에 떠 둔다(_template). 비교도 이 사본으로
    한다. 그래서 가운데 파일에 저장해도 비교 기준은 그대로고, 병합한 칸은 파랑으로 남는다.
  · 저장할 때마다 원본에서 새로 만든다. 결정 좌표가 원본 기준이라, 이미 고친 파일 위에 다시
    쓰면 지운·붙인 행만큼 어긋난다(2파일에서 실측된 사고). 병합을 취소하고 다시 저장하면
    결과에서도 빠진다.
  · 시트를 옮겨 다녀도 결정은 시트별로 남고(_sheet_cache), 저장은 모든 시트를 함께 쓴다.
  · '수식 포함' 은 저장할 때의 상태가 병합 준비와 이미 병합한 칸 모두에 적용된다. 마지막 저장과 달라지면
    저장할 것이 있는 것으로 본다(_mode_changed). 닫기 · F5 는 묻지 않는다.
  · 결과 파일이 이 화면 밖에서 바뀌었으면 덮어쓰지 않는다.

여섯 방향 — 결과 파일을 따로 받지 않은 보통의 비교에서는 **어느 파일에서 어느 파일로든** 보낸다
(나란한 세 브랜치의 같은 표를 놓고 서로 맞추는 용도). 결정은 받는 파일마다 따로 두고(_targets),
규칙과 저장은 '그 파일을 가운데에 둔 모양'(_Persp · diff3_engine.perspective)으로 위와 똑같이
태운다 — 양옆도 열 때 사본을 떠 두고(_snap) 그 사본에서 매번 새로 만든다. 결과 파일을 받은 병합
(P4V)은 가운데로 가는 두 방향뿐이다(_apply_mode).
"""
import os
import shutil
import stat
import tempfile

from PyQt5.QtCore import Qt, QThread, pyqtSignal, pyqtSlot
from PyQt5.QtGui import QIcon, QKeySequence
from PyQt5.QtWidgets import (
    QAbstractItemView, QHBoxLayout, QMessageBox, QPushButton,
    QShortcut, QSplitter, QVBoxLayout, QWidget,
)

from .change_nav import ChangeNav
from .colref import get_column_letter
from . import confirm, file_errors, value_notes
from .compare_toolbar import DIFF_ONLY_TIP, FORMULA_TIP3, add_legend, build_find_box, make_find_matcher
from .diff3_engine import (S3_BOTH, S3_CONFLICT, S3_LEFT, S3_RIGHT, S3_SAME, SRC_LEFT,
                           SRC_RIGHT, auto_merge_plan, columns_may_shift, match_columns3, perspective,
                           unnamed_tail_differs, usable_col_meta3)
from .diff3_model import (ROLE_BASE, ROLE_LEFT, ROLE_RIGHT, TARGET_PERM, Diff3TableModel,
                          src_role, src_token)
from .worker_delivery import connect_read, finish_workers
from .diff3_workers import (Diff3Worker, Formula3Worker, Load3Worker, Merge3Worker,
                            Sheet3DiffWorker)
from .diff_engine import column_doubt, count_changed_masked, keep_mask
from .file_replace import file_stat as _stat
from .header_row import auto_key3
from .loaders import clear_values_cache, list_sheet_names
from .merge3_build import plan_stage
from .merge_notes import (READ_ONLY_HINT, ArrayEffects, Effects, array_effects, array_text,
                          auto_header_note, blocked_reason, effects_text,
                          formula_cells, formula_result_text, formulas_text,
                          is_read_only, layout3, merge_effects,
                          misplaced_new_rows, tail_rows_text, unlike_arrays)
from .panels import FilePanel
from .prefs import (add_path_history, load_last_key, load_last_key_name,
                    load_last_sheet, load_sheet_key, save_last_sheet, save_sheet_key)
from .theme import APP_QSS, DIFF_COLORS, ext_tab_icon, ui_font
from .value_notes import moved_rows
from .widgets import FreezeController, MinimapScrollBar, SheetTabBar
from .xlsx_writer import _is_file_locked
from . import save_guard
from .diff_engine import name_text
from .loaders import (array_ranges, delimiter_note, json_section_note, text_decode_note,
                      uncached_formulas, with_extra_keys)
from .merge_notes import order_notes, uncached_note

_WRITABLE = (".xlsx", ".xlsm")
_SRC_IDX = {SRC_LEFT: 0, SRC_RIGHT: 2}          # row_meta3 · col_meta3 자리
_HISTORY_SIDE = {ROLE_LEFT: "a", ROLE_BASE: "m", ROLE_RIGHT: "b"}
_ROLES = (ROLE_LEFT, ROLE_BASE, ROLE_RIGHT)
_ROLE_POS = {ROLE_LEFT: 0, ROLE_BASE: 1, ROLE_RIGHT: 2}     # 셀·row_meta3·col_meta3 자리
_ROLE_NAME = {ROLE_LEFT: "왼쪽", ROLE_BASE: "가운데", ROLE_RIGHT: "오른쪽"}
# 병합 준비 방향 "출처>대상". 앞의 둘이 Alt+→ / Alt+← 다(ExcelTableView.stage_choices 규칙).
# 결과 파일을 따로 받은 병합(P4V)은 쓰는 곳이 결과 하나뿐이라 가운데로 가는 둘만 쓴다.
_DIRECTIONS = ((ROLE_LEFT, ROLE_BASE), (ROLE_RIGHT, ROLE_BASE),
               (ROLE_BASE, ROLE_LEFT), (ROLE_RIGHT, ROLE_LEFT),
               (ROLE_BASE, ROLE_RIGHT), (ROLE_LEFT, ROLE_RIGHT))

# 자동 병합을 하지 않는 이유(_risk_of) → 안내 창에 이어 쓸 (잘못 연결되는 것, 할 일).
# 상태바에는 '이유(자동 병합 제외)' 로 나온다.
_RISK_HEADS = "파일마다 머리글이 다릅니다"
_RISK_TAIL = "머리글에 이름이 없는 열의 구성이 파일마다 다릅니다"
_RISK_COLS = "머리글로 연결한 열의 데이터가 서로 다릅니다"
_RISK_ORDER = "키 열이 없어 행 순서로 비교했습니다"
_RISK_NUMBERS = "키 열의 번호가 다시 매겨져 같은 번호가 서로 다른 행을 가리킵니다"
_USE_HEADER_ROW = "열 이름이 모두 있는 행을 키 행으로 설정하거나, 병합할 셀을 직접 선택하세요."
_USE_SHARED_KEY = "모든 파일에 있는 열을 키 열로 설정하거나, 병합할 셀을 직접 선택하세요."
_RISK_HELP = {
    _RISK_HEADS: ("열이", _USE_SHARED_KEY),
    _RISK_TAIL: ("열이", _USE_HEADER_ROW),
    _RISK_COLS: ("열이", _USE_HEADER_ROW),
    _RISK_ORDER: ("행이", _USE_SHARED_KEY),
    _RISK_NUMBERS: ("행이", "행마다 고유한 값이 있는 다른 열을 키 열로 설정하거나, 병합할 셀을 직접 선택하세요."),
}

_FORMULA_ONLY = "값이 같고 수식만 다른 셀은 3파일 비교에서 병합할 수 없습니다. 일반 수식은 두 파일 비교에서 병합할 수 있습니다."


def _choices(directions) -> tuple:
    return tuple((f"{_ROLE_NAME[s]} → {_ROLE_NAME[t]}", f"{s}>{t}") for s, t in directions)


class _Persp:
    """대상 파일 하나를 **가운데에 둔 모양**과 그 파일에 걸린 결정 — 병합 준비 규칙 한 벌.

    규칙(지운 행은 행째로, 새 행은 키 없는 행이 안 되게, 한쪽에만 있는 열은 병합 불가 …)은
    모두 '가운데에 쓴다'로 짜여 있다. 대상이 왼쪽·오른쪽이어도 같은 규칙을 태우려고, 그 파일을
    가운데에 둔 매트릭스(diff3_engine.perspective)와 그 파일의 결정을 묶어 넘긴다. 여기서
    SRC_LEFT/SRC_RIGHT 는 이 모양의 왼쪽/오른쪽 자리 파일이다(실제 파일은 src_role).
    화면 좌표 (r, c) 는 어느 모양에서나 같다.
    """

    def __init__(self, role, matrix, row_meta, col_meta, staged, merged, presence):
        self.role = role
        self.matrix, self.row_meta, self.col_meta = matrix, row_meta, col_meta
        self.staged, self.merged = staged, merged
        self.presence = presence           # 이 시트가 (왼쪽 자리, 가운데 자리, 오른쪽 자리) 파일에 있나

    def name(self, src=None) -> str:
        return _ROLE_NAME[self.role if src is None else src_role(self.role, src)]

    def row_has(self, r, src) -> bool:
        return r < len(self.row_meta) and self.row_meta[r][_SRC_IDX[src]] is not None

    def blocked(self, src) -> str:
        """이 시트에서 src 쪽 값을 가져올 수 없는 이유. 가져올 수 있으면 ""."""
        pl, pb, pr = self.presence
        if not pb:
            return f"{self.name()} 파일에 이 시트가 없어 병합할 수 없습니다."
        if not (pl if src == SRC_LEFT else pr):
            return (f"{self.name(src)} 파일에 이 시트가 없습니다. 시트를 삭제하는 병합은 "
                    f"지원하지 않으며 {self.name()} 파일의 내용이 유지됩니다.")
        return ""

    def unmergeable(self, cell, src) -> bool:
        """대상에 쓸 자리가 없거나(그 열이 대상에 없음), 쓰면 멀쩡한 열을 비우게 되는 칸
        (소스에 그 열이 없는데 행은 있음). 2파일 _unmergeable_cells · build_side_patches 와 같은 규칙."""
        cm = self.col_meta
        if not cm:
            return False
        r, c = cell
        if not (0 <= c < len(cm)):
            return True
        src_col, base_col = cm[c][_SRC_IDX[src]], cm[c][1]
        if base_col is None:
            return True
        return src_col is None and self.row_has(r, src)

    def writable(self, c) -> bool:
        """대상 파일에 그 열이 있나 — 없으면 쓸 자리가 없다(열 삽입은 하지 않는다)."""
        cm = self.col_meta
        return not cm or (0 <= c < len(cm) and cm[c][1] is not None)

    def noop(self, cell, src) -> bool:
        """가져와도 대상이 그대로인 칸 — 그쪽 값이 대상 값과 같다(예: 왼쪽만 바뀐 칸에 '오른쪽 →').
        충돌 칸은 아니다 — 대상 값과 같은 쪽을 고르는 것도 충돌을 푸는 결정이다(행 단위 충돌에서
        남긴 쪽의 안 바뀐 칸을 고를 수 없어 충돌이 영영 남던 문제)."""
        r, c = cell
        st, lv, bv, rv = self.matrix[r][c]
        if st == S3_SAME:
            return True
        if st == S3_CONFLICT:
            return False
        val = lv if src == SRC_LEFT else rv
        removal = (not self.row_has(r, src)) and self.row_meta[r][1] is not None
        return val == bv and not removal

    def decision_of(self, cell):
        return self.staged.get(cell) or self.merged.get(cell)

    def auto_src(self, r, c):
        """충돌 없는 칸을 채울 출처 — auto_merge_plan 과 같은 규칙. '양쪽이 같게' 칸은 값이 같으니
        가져올 수 있는 쪽으로(한쪽 파일에 시트·열이 없으면 다른 쪽에서)."""
        st = self.matrix[r][c][0]
        cands = {S3_LEFT: (SRC_LEFT,), S3_RIGHT: (SRC_RIGHT,),
                 S3_BOTH: (SRC_LEFT, SRC_RIGHT)}.get(st, ())
        for src in cands:
            if not self.blocked(src) and not self.unmergeable((r, c), src):
                return src
        return None

    def row_owner(self, r):
        """대상에 없는 행을 **한 파일에서 행째로** 가져왔으면 그 출처, 아니면 None(칸마다 고르거나 자동 병합이
        두 쪽을 섞은 행). 충돌 칸은 사람 몫으로 남아 있을 수 있어 보지 않는다."""
        if self.row_meta[r][1] is not None:
            return None
        owner = None
        for c, cell in enumerate(self.matrix[r]):
            d = self.decision_of((r, c))
            if d is None:
                if cell[0] not in (S3_SAME, S3_CONFLICT) and self.writable(c):
                    return None
            elif owner not in (None, d):
                return None
            else:
                owner = d
        return owner

    def complete_rows(self, rows, owners=None, leave_conflicts: bool = True) -> dict:
        """행째로만 의미가 있는 결정을 행 전체로 맞춘다 → 새로 걸 {(r, c): 출처}. 키를 바꿔 되살린 결정이
        행의 일부만 덮을 때 쓴다(병합 준비는 merge3_build.plan_stage 가 처음부터 행 전체로 정한다).

        · 한쪽이 **지운 행**을 그쪽으로 골랐으면, 그 행의 바뀐 칸 전체를 같은 쪽으로(일부만이면
          키 없는 반쪽 행이 남는다 — 키를 바꿔 결정을 되살릴 때 열 일부를 못 찾아 생겼다).
        · **대상에 없는 행**(새 행)에 결정이 하나라도 있으면, 아직 안 고른 충돌 없는 칸을 자동
          병합 규칙으로 채운다 — 충돌 칸 하나만 골라 저장하면 키 없는 행이 들어갔다(검토 실측).
          한 파일에서 행째로 가져온 행(owners[r])은 그 파일 값으로만 채운다. 그 파일이 빈칸인 칸을 자동
          병합 규칙으로 채우면 고르지 않은 제3 파일 값이 섞인다.
        """
        owners = owners or {}
        add = {}
        for r in rows:
            row = self.matrix[r]
            meta = self.row_meta[r]
            decided = {c: self.decision_of((r, c)) for c in range(len(row))}
            decided = {c: d for c, d in decided.items() if d}
            if not decided:
                continue
            if meta[1] is not None:
                for src, i in _SRC_IDX.items():
                    if meta[i] is None and src in decided.values():
                        for c, cell in enumerate(row):
                            if cell[0] != S3_SAME and decided.get(c) != src \
                                    and not self.unmergeable((r, c), src):
                                add[(r, c)] = src
            else:
                owner = owners.get(r)
                for c, cell in enumerate(row):
                    if c in decided or cell[0] == S3_SAME:
                        continue
                    if owner:
                        if self.writable(c) and not (leave_conflicts and cell[0] == S3_CONFLICT):
                            add[(r, c)] = owner
                        continue
                    if cell[0] == S3_CONFLICT:
                        continue
                    src = self.auto_src(r, c)
                    if src:
                        add[(r, c)] = src
        return add


def _dot(*parts) -> str:
    return " · ".join(p for p in parts if p)


def _counts_text(counts) -> str:
    """저장 완료 창 · 상태바 — 이번 결과가 원본과 달라진 것(write_merge3 의 counts, 모든 시트 합계)."""
    if not counts:
        return ""
    made = _dot(*(f"{label} {counts[key]}{unit}" for key, label, unit in (
        ("cells", "수정된 셀", "개"), ("new_rows", "새 행", "개"), ("del_rows", "삭제된 행", "개"),
        ("del_cols", "삭제된 빈 열", "개")) if counts[key]))
    return made or "변경된 셀 없음"


def _side_effects_text(counts) -> str:
    if not counts:
        return ""
    return _dot(effects_text(Effects(counts["formulas"], counts["blanks"], counts["errors"])),
                array_text(ArrayEffects((None,) * counts["array_lost"], 0, counts["array_rest"])),
                tail_rows_text(counts["tail"]))


def _rm_readonly(func, path, _exc):
    """rmtree 가 읽기 전용 파일에서 멈추지 않게 — 속성을 풀고 한 번 더."""
    try:
        os.chmod(path, stat.S_IWRITE | stat.S_IREAD)
        func(path)
    except OSError:
        pass


class Diff3View(QWidget, ChangeNav):
    title_changed = pyqtSignal()         # 연 파일이 바뀌었을 수 있다 — MainWindow 가 탭 제목을 다시 적는다

    def __init__(self, status_bar, parent=None):
        super().__init__(parent)
        self.status = status_bar
        self._read_owner = object()
        self._save_owner = object()
        self._closing = False
        self._load_worker = None
        self._diff_worker = None
        self._sheet_worker = None
        self._merge_worker = None
        self._diff_token = 0
        self._sheet_token = 0
        self._load_ctx = None
        self._result_path = ""
        self._result_saved = False         # P4V 병합 — 결과 파일을 이 화면에서 한 번이라도 썼나
        # 마지막 저장이 파일에 넣은 결정 {role: {시트: {칸: 출처}}}. 저장 대기 여부와 '푼 병합' 은 지금 결정을
        # 이것과 대조해 센다 — 동작마다 따로 표시하던 때는 저장한 칸을 다시 준비했다 취소하면 푼 것으로 세지
        # 않았고(닫기·F5 가 묻지 않음), 준비가 0 이 돼도 저장 대기로 남아 Ctrl+S 가 막혔다(v237 검수).
        self._saved = {r: {} for r in _ROLES}
        # 저장한 결정 중 키를 바꿔 새 매트릭스에서 다시 찾지 못한 칸 — 되살릴 수 없으니 저장할 때까지 센다.
        self._lost = {r: set() for r in _ROLES}
        self._saved_mode: dict = {}        # 역할 → 마지막 저장이 '수식 포함' 이었나
        self._result_synced = False        # P4V — 결과 파일이 '원본 + 마지막 저장 결정' 인 것을 아는가
        self._auto_on_load = False         # P4V 병합(결과 파일 있음) — 처음 여는 시트는 자동 병합 준비
        self._tmpdir = None
        self._template = ""                # 가운데 원본 사본 — 비교 기준이자 저장의 바탕
        self._raw = ([], [], [])
        # 키(행·열)는 2파일의 전역 설정을 물려받지 않는다 — 다른 표에서 B열을 키로 잡은 뒤 ID 가 A열인
        # 표를 P4V 로 병합하면 이름 열이 키가 돼 같은 ID 행이 둘 생겼고, 전역 키 행이 2행이면 첫 데이터
        # 행을 머리글로 써서 열이 밀린 채 저장됐다(검토 실측). 시트별로 기억한 키를 쓰고
        # (_apply_remembered_key), 없으면 1행·A열. 행 순서(-1)로도 시작하지 않는다.
        self._key_row = 0
        self._key_col = 0
        self._excluded_cols: set = set()
        self._col_match = None             # match_columns3 원본(키와 무관)
        self._col_meta3 = None
        self._matrix: list = []
        self._row_meta: list = []
        self._row_masks: list = []
        self._conf_masks: list = []
        # 결정. 세 모델에 **참조로** 넘어가므로 리셋은 언제나 .clear()/.update() 로.
        self._staged: dict = {}            # 이번에 고른 것(주황) {(r, c): SRC_LEFT|SRC_RIGHT}
        self._merged: dict = {}            # 저장에 들어간 것(파랑)
        # 대상 파일별 결정 {역할: (staged, merged)}. 가운데 것이 위의 _staged · _merged 다(같은 객체).
        # 왼쪽·오른쪽이 대상인 결정의 출처는 그 파일을 가운데에 둔 모양 기준이다(_Persp).
        self._targets = {ROLE_BASE: (self._staged, self._merged),
                         ROLE_LEFT: ({}, {}), ROLE_RIGHT: ({}, {})}
        self._undo: list = []              # [[(대상, cell, 준비였던 출처, 병합이었던 출처), ...]]
        self._persp_cache: dict = {}       # 역할 → (매트릭스 ref, (matrix, row_meta, col_meta))
        self._snap: dict = {}              # 역할 → 읽을 파일(세션 시작 때 떠 둔 사본, 없으면 원래 경로)
        self._out_stats: dict = {}         # 역할 → 저장할 파일의 (수정 시각, 크기) — 바깥 변경 감지
        self._saving_role = ROLE_BASE
        self._diff_only = False
        self._sheet_names: list = []
        self._current_sheet = None
        self._sheet_cache: dict = {}       # 결정이 있는 시트를 떠날 때 그 상태 그대로
        self._visited: set = set()
        self._changed_sheets = None        # Sheet3DiffWorker 결과(모르면 None)
        self._pending_sheet_diff = None
        self._carry = None                 # 키를 바꿔 다시 비교할 때 되살릴 결정
        self._computing = False            # 읽기·비교 중 — 그동안 결정·저장을 받지 않는다
        self._compared = False             # 지금 시트의 비교가 끝났나(빈 시트도 참) — 저장할 수 있는 때
        self._formulas: dict = {}          # 시트 → {역할: 수식 칸 좌표}. None 이면 읽는 중
        self._save_waiting = None          # 저장 질문에 적을 수식 위치를 기다리는 저장의 대상 파일
        self._save_in_flight = False       # 저장 시작 ~ 완료 처리(워커 스레드가 끝나기 전에 풀린다)
        self._session_after_save = False   # 저장 중에 미뤄 둔 다시 열기
        self._moved = (0, 0)               # 지금 매트릭스에서 왼쪽·오른쪽이 순서를 바꾼 행 수
        self._loading = False              # 시트를 읽는 중 — _raw 가 아직 이 시트 것이 아니다
        self._session = 0                  # 세 파일을 새로 열 때마다 +1 — 늦게 끝난 저장 결과 거르기
        self._key_base = self._key_col     # 키 열 = **가운데 파일의** 몇 번째 열(화면 열은 열 맞춤에 따라 달라진다)
        self._matrix_key = (self._key_col, self._key_row)   # 지금 매트릭스를 만든 키
        self._key_auto = False             # 키 행을 제목 줄 아래에서 저절로 찾았나(auto_key3)
        self._matrix_col_match = None      # 지금 매트릭스를 만든 열 맞춤
        # 자동 병합이 위험한 이유("" = 없음) — 지금 매트릭스 기준. 열을 위치로 맞췄는데 머리글이
        # 다르거나, 행 순서로 맞췄는데 행 수가 다르면 짝이 어긋날 수 있다.
        self._auto_risk = ""
        self._risk_note = ""               # 그 이유와 내용으로 짝지은 행 수를 적은 상태바 안내
        self._pending_risk = ""            # 계산 중인 비교의 위험(결과가 도착하면 확정)
        self._ambiguous: set = set()       # 내용으로 짝지은 행(키가 비었거나 겹침) — 자동 병합 제외
        self._read_stats = None            # 읽는 세 파일의 처음 상태 — 값 외 차이가 같은 파일을 읽었는지 본다
        self._session_paths = None         # 지금 비교 중인 (왼쪽, 가운데, 오른쪽) — 경로칸 글자와 별개
        self._sheet_in: dict = {}          # 시트 → (왼쪽, 가운데, 오른쪽 에 있나)
        self._open_conf: dict = {}         # 시트 → (남은 충돌, 고르지 않은 변경, 그중 병합 불가) 칸 수
        self._formula_only: dict = {}      # 열어 본 시트 → 값은 같고 수식만 다른 셀 수(확인이 끝난 시트만)
        self._syncing_scroll = False
        self._syncing_selection = False
        self._syncing_split = False
        self._find_cache = None            # (열쇠, 매트릭스 ref, 칸 목록) — _find_cells
        self._init_nav()

        self._build_ui()
        for p in self.panels.values():
            p.table.set_key_col(self._key_col)
            p.table.set_key_row(self._key_row)
        self.setStyleSheet(APP_QSS)
        for seq, slot in (("Ctrl+Z", self._undo_last),
                          ("Ctrl+D", self._toggle_diff_only_shortcut),
                          ("F5", self._on_refresh_shortcut),
                          ("Alt+Up", lambda: self._goto_btn(self.prev_diff_btn, -1, False)),
                          ("Alt+Down", lambda: self._goto_btn(self.next_diff_btn, +1, False)),
                          # 아직 고르지 않은 충돌로 — 버튼은 없고 단축키만(변경 이동 버튼이 켜져 있을 때)
                          ("Alt+Shift+Up", lambda: self._goto_btn(self.prev_diff_btn, -1, True)),
                          ("Alt+Shift+Down", lambda: self._goto_btn(self.next_diff_btn, +1, True)),
                          ("Alt+PgDown", lambda: self._goto_changed_sheet(+1)),
                          ("Alt+PgUp", lambda: self._goto_changed_sheet(-1)),
                          ("Ctrl+F", self._focus_find),
                          ("Ctrl+S", self._save)):
            sc = QShortcut(QKeySequence(seq), self)
            sc.setContext(Qt.WidgetWithChildrenShortcut)
            sc.activated.connect(slot)

    # ── 저장 대기 ──────────────────────────────────────────────────────────
    def _decided_sheets(self, role: str) -> dict:
        """{시트: (staged, merged)} — 지금 시트와 떠나 둔 시트."""
        out = {self._current_sheet: self._targets[role]}
        for name, s in self._sheet_cache.items():
            if name != self._current_sheet:
                out[name] = ((s["staged"], s["merged"]) if role == ROLE_BASE
                             else s["side"].get(role, ({}, {})))
        return out

    def _unmerged_cells(self, role: str) -> int:
        """저장한 결정 중 지금은 풀려 있는 칸 수."""
        now = self._decided_sheets(role)
        n = len(self._lost[role])
        for sheet, cells in self._saved[role].items():
            st, mg = now.get(sheet, ({}, {}))
            n += sum(1 for k in cells if k not in st and k not in mg)
        return n

    def _is_dirty(self, role: str) -> bool:
        """지금 결정 ≠ 마지막 저장 때 결정(준비 칸은 언제나 저장한 것과 다르다 — _put)."""
        return (any(st for st, _mg in self._decided_sheets(role).values())
                or self._unmerged_cells(role) > 0)

    @property
    def _dirty_t(self) -> dict:
        return {r: self._is_dirty(r) for r in _ROLES}

    def _savable(self, role: str) -> bool:
        """저장할 것이 있나. P4V 병합은 바꿀 칸이 0 이어도 결과를 한 번은 써야 병합이 끝난다. F5 로 다시 열어도
        결과 파일에 앞서 저장한 값이 남아 있을 수 있어 다시 쓸 수 있게 둔다."""
        return (self._is_dirty(role) or self._mode_changed(role)
                or (role == ROLE_BASE and bool(self._result_path) and not self._result_synced))

    # ── 수식 포함 ──────────────────────────────────────────────────────────
    def _has_workbooks(self) -> bool:
        """수식을 주고받을 수 있나 — 수식을 읽고 쓰는 형식(.xlsx · .xlsm)이 둘은 있어야 한다."""
        return sum(os.path.splitext(p)[1].lower() in _WRITABLE for p in self._session_paths or ()) > 1

    def _formulas_on(self) -> bool:
        """'수식 포함' 이 켜져 있나 — 버튼 대신 언제나 이것을 읽는다(형식이 맞지 않으면 켜져 있어도 거짓)."""
        return self.formula_btn.isChecked() and self._has_workbooks()

    def _formula_sheets(self) -> dict | None:
        """'수식 포함' 저장에 넘길 {시트: 머리글 행}(행 순서 비교는 -1), 꺼져 있으면 None.
        열이나 행의 짝이 불확실한 시트는 뺀다 — 수식은 사용자가 보지 않은 행 · 열의 짝까지 따라가므로 틀린 참조가
        남을 수 있다. 그 시트의 수식은 값으로 저장된다."""
        if not self._formulas_on():
            return None
        seen = {name: (s["risk"], s["key"]) for name, s in self._sheet_cache.items()}
        seen[self._current_sheet] = self._auto_risk, self._matrix_key
        return {name: row if col >= 0 else -1 for name, (risk, (col, row)) in seen.items()
                if risk in ("", _RISK_ORDER)}

    def _mode_changed(self, role: str) -> bool:
        """이미 병합한 칸이 다음 저장에서 달라지나 — 저장은 모든 결정을 원본에서 다시 쓰므로, 마지막 저장 뒤에
        '수식 포함' 을 바꾸면 병합한 칸도 새 상태로 저장된다."""
        return (self._saved_mode.get(role, self._formulas_on()) != self._formulas_on()
                and any(mg for _st, mg in self._decided_sheets(role).values()))

    def _on_formula_toggled(self, checked: bool):
        for p in self.panels.values():
            p.table.model().ask_formulas = checked
        if not self.formula_btn.isEnabled():
            return
        self._set_buttons_enabled(True)
        if not any(map(self._mode_changed, _ROLES)):
            self._redraw_status()
            return
        summary = self._summary()

        def compose():
            n = sum(len(mg) for role in _ROLES if self._mode_changed(role)
                    for _st, mg in self._decided_sheets(role).values())
            return (f"다음 저장 시 병합된 셀 {n:,}개에도 적용됩니다.  | " if n else "") + summary
        self._show_composed(compose)

    def _put(self, role: str, cell, src: str):
        """결정 하나를 건다. 마지막 저장에 이미 들어간 것과 같으면 준비가 아니라 병합됨으로 되돌린다."""
        st, mg = self._targets[role]
        if self._saved[role].get(self._current_sheet, {}).get(cell) == src:
            st.pop(cell, None)
            mg[cell] = src
        else:
            mg.pop(cell, None)
            st[cell] = src

    # ── UI ─────────────────────────────────────────────────────────────────
    def _button(self, text, tip, slot=None, checkable=False):
        b = QPushButton(text)
        b.setFixedHeight(36)
        b.setFont(ui_font(10))
        b.setToolTip(tip)
        b.setEnabled(False)
        b.setFocusPolicy(Qt.NoFocus)     # 눌러도 키보드 포커스는 표에 남긴다(2파일과 같음)
        if checkable:
            b.setCheckable(True)
            b.setObjectName("toggle_btn")
        if slot is not None:
            b.clicked.connect(slot)
        return b

    def _build_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(8, 8, 8, 8)
        root.setSpacing(6)

        # ── 툴바 1행 — 2파일 화면(DiffView)과 같은 버튼·같은 순서·같은 자리 ──
        # 변경점만 보기 · 수식 포함 · 새로고침 · 이전/다음 변경 · 찾기 · (범례). 저장도 2파일처럼 패널 경로칸 옆
        # 아이콘이다(아래). 두 화면을 오가도 손이 같은 자리로 가게 한다.
        bar = QHBoxLayout()
        self.diff_only_btn = self._button("변경점만 보기", DIFF_ONLY_TIP,
                                          checkable=True)
        self.diff_only_btn.toggled.connect(self._on_diff_only_toggled)
        self.formula_btn = self._button("수식 포함", FORMULA_TIP3, checkable=True)
        self.formula_btn.toggled.connect(self._on_formula_toggled)
        self.refresh_btn = self._button("새로고침", "파일을 다시 불러와 비교합니다 (F5)",
                                        self._run_refresh)
        self.prev_diff_btn = self._button("◀ 이전 변경", "이전 변경 셀로 이동 (Alt+↑)\n이전 미해결 충돌로 이동 (Alt+Shift+↑)",
                                          lambda: self._goto(-1, False))
        self.next_diff_btn = self._button("다음 변경 ▶", "다음 변경 셀로 이동 (Alt+↓)\n다음 미해결 충돌로 이동 (Alt+Shift+↓)",
                                          lambda: self._goto(+1, False))
        for w in (self.diff_only_btn, self.formula_btn, self.refresh_btn, self.prev_diff_btn, self.next_diff_btn):
            bar.addWidget(w)
        bar.addSpacing(16)
        bar.addLayout(build_find_box(
            self, "찾을 내용 (Ctrl+F)", self._goto_find,
            "셀 값 검색 (다음: Enter, 이전: Shift+Enter)",
            with_word=True), 1)
        bar.addStretch()
        add_legend(bar, [(lbl, DIFF_COLORS[key]) for lbl, key in (
            ("변경", "modified"), ("같게 바뀜", "both"), ("충돌", "conflict"), ("값 외 차이", "noted"),
            ("준비", "staged"), ("병합", "merged"))])
        root.addLayout(bar)

        # 충돌 이동 · 자동 병합 버튼은 두지 않는다 — 화면을 2파일과 같게 한다. 둘은 '가운데가 공통
        # 기준이고 결과도 가운데 하나'일 때의 개념인데, 세 파일이 서로 주고받는 비교에서는 쓰는 곳이
        # 셋이라 뜻이 흐려진다. 결과 파일을 받은 병합(P4V)에서는 열 때 자동 병합이 이미 걸리고
        # (_on_diff_ready), 남은 충돌은 Alt+Shift+↑/↓ 로 가며, 저장 전에 고르지 않은 충돌을 묻는다.

        splitter = QSplitter(Qt.Horizontal)
        self.panels = {}
        for role, label in ((ROLE_LEFT, "왼쪽"), (ROLE_BASE, "가운데 (기준)"),
                            (ROLE_RIGHT, "오른쪽")):
            p = FilePanel(label, role, model=Diff3TableModel(role),
                          history_side=_HISTORY_SIDE[role], drop_hint=False)
            p.table.model().set_targets(self._targets)
            self.panels[role] = p
            splitter.addWidget(p)
        self.panel_l = self.panels[ROLE_LEFT]
        self.panel_b = self.panels[ROLE_BASE]
        self.panel_r = self.panels[ROLE_RIGHT]
        # 저장 = 2파일과 같은 자리(패널 경로칸 옆 아이콘) — 그 패널 파일에 걸린 병합 준비를 그 파일에
        # 쓴다. 결과 파일을 따로 받은 병합에서는 양옆 버튼을 숨긴다(_apply_mode).
        self.save_btn = self.panel_b.save_btn
        for role, p in self.panels.items():
            p.save_btn.clicked.connect(lambda _=False, r=role: self._save(r))
        splitter.setSizes([600, 600, 600])
        root.addWidget(splitter, 1)

        self.sheet_tabs = SheetTabBar()
        self.sheet_tabs.setObjectName("sheet_tabs")
        self.sheet_tabs.setExpanding(False)
        self.sheet_tabs.setDrawBase(True)
        self.sheet_tabs.setElideMode(Qt.ElideNone)
        self.sheet_tabs.setUsesScrollButtons(True)
        self.sheet_tabs.setFont(ui_font(9))
        self.sheet_tabs.currentChanged.connect(self._on_sheet_tab_changed)
        self.sheet_tabs.hide()
        root.addWidget(self.sheet_tabs)

        # 미니맵 스크롤바 → 틀 고정 순서(2파일과 같음 — 스크롤 동기화 배선보다 먼저 교체)
        for p in self.panels.values():
            p.table.setVerticalScrollBar(MinimapScrollBar(Qt.Vertical, p.table))
            p.table.setHorizontalScrollBar(MinimapScrollBar(Qt.Horizontal, p.table))
        self._freeze = {role: FreezeController(p.table) for role, p in self.panels.items()}
        for _fc in self._freeze.values():
            _fc.peers = tuple(self._freeze.values())   # 고정 열 수를 표끼리 같게 정한다

        for src in self.panels.values():
            t = src.table
            t.horizontalScrollBar().valueChanged.connect(
                lambda v, s=t: self._mirror_scroll(s, "h", v))
            t.verticalScrollBar().valueChanged.connect(
                lambda v, s=t: self._mirror_scroll(s, "v", v))
            for dst in self.panels.values():
                if dst is not src:
                    t.column_resized.connect(dst.table.apply_column_width)
                    t.row_resized.connect(dst.table.apply_row_height)
            t.selectionModel().selectionChanged.connect(
                lambda *_, s=src: self._sync_selection(s))
            t.selectionModel().selectionChanged.connect(lambda *_: self._maybe_load_formulas())
            t.drag_selection_finished.connect(lambda s=src: self._sync_selection(s))
            src.v_split.splitterMoved.connect(lambda _p, _i, s=src: self._sync_splitter(s))

        for role, p in self.panels.items():
            p.table.stage_requested.connect(self._stage_selected)
            p.table.unstage_requested.connect(self._unstage_selected)
            p.table.key_col_changed.connect(self._on_key_col_changed)
            p.table.key_row_changed.connect(self._on_key_row_changed)
            p.table.columns_exclude_set.connect(self._on_columns_exclude_set)
            p.file_loaded.connect(lambda path, r=role: self._on_file_loaded(r, path))
            p.path_restored.connect(self.title_changed)
            p.folder_loaded.connect(lambda _p, p=p: self._refuse_folder(p))
            p.status_message.connect(self.status.showMessage)
            p.load_guard = self._confirm_new_files

        self._update_result_label()
        self.status.showMessage(
            "왼쪽, 가운데(기준), 오른쪽 파일을 선택하면 비교합니다.  "
            "| 셀 선택 후 우클릭 → 병합 준비 → 저장")

    # ── 진입점 ─────────────────────────────────────────────────────────────
    def load3(self, left: str = "", base: str = "", right: str = "", result: str = "",
              record: bool = True):
        """MainWindow 진입점. result 가 있으면 P4V 병합 — 그 파일에 쓰고 가운데는 읽기만 한다."""
        for role, path in ((ROLE_LEFT, left), (ROLE_BASE, base), (ROLE_RIGHT, right)):
            if path:
                self.panels[role].set_path(path)
                if record and os.path.isfile(path):
                    add_path_history(_HISTORY_SIDE[role], path)
        self._result_path = result or ""
        self._result_saved = False
        self._auto_on_load = bool(result)
        self._update_result_label()
        self._start_session()

    def _panel_paths(self) -> tuple:
        return tuple(self.panels[r].get_path() for r in (ROLE_LEFT, ROLE_BASE, ROLE_RIGHT))

    def paths(self) -> tuple:
        """지금 비교 중인 세 파일 — 저장이 끝난 뒤 열 새 파일을 이미 받아들였으면 패널의 경로와 다르다."""
        return self._session_paths or self._panel_paths()

    def result_path(self) -> str:
        return self._result_path

    def out_path(self) -> str:
        """저장할 파일 — 결과 파일, 없으면 **비교 중인** 가운데 파일(경로칸 글자가 아니라)."""
        return self._result_path or self.paths()[1]

    def tab_title(self) -> str:
        l, b, r = self.paths()
        p = b or l or r
        return f"{os.path.basename(p)} · 3파일" if p else "3파일 비교"

    def tab_paths(self) -> list:
        """탭 툴팁에 적을 [(이름, 경로)]."""
        return [*zip((_ROLE_NAME[role] for role in _ROLES), self.paths()), ("결과", self._result_path)]

    def tab_icon(self):
        for p in self.paths():
            if p:
                return ext_tab_icon(os.path.splitext(p)[1].lower())
        return QIcon()

    def _forget_waiting_save(self):
        """수식 위치를 기다리던 저장을 그만둔다 — 상태바에 켜 둔 막대와 안내도 함께 지운다."""
        if self._save_waiting is not None:
            self._save_waiting = None
            self.status.discard_progress(self._save_owner)

    def shutdown(self):
        self._forget_waiting_save()
        finish_workers(self, self._merge_worker)
        self._drop_template()

    def _update_result_label(self):
        # 저장 아이콘은 가운데 패널에 있지만, P4V 병합이면 쓰는 곳이 가운데가 아니라 결과 파일이다 —
        # 그 경로를 툴팁(_save_tip)과 가운데 패널 제목에 적는다.
        if self._result_path:
            title = f"가운데 (기준) → 결과: {os.path.basename(self._result_path)}"
        else:
            title = "가운데 (기준)"
        self.panel_b.title_label.setText(title)
        self.panel_b.title_label.setToolTip(self._result_path)
        self._apply_mode()

    def _apply_mode(self):
        """결과 파일을 따로 받은 병합(P4V)과 보통의 3파일 비교를 가른다.

        · P4V 병합 — 쓰는 곳은 결과 하나. 가운데로 가는 두 방향만 두고 양옆 저장 버튼은 숨긴다.
          왼쪽(theirs)·기준은 P4V 의 임시 파일이라 써도 버려진다.
        · 보통의 비교 — 세 파일이 서로 주고받는다. 여섯 방향, 패널마다 저장 버튼.
        """
        merge = bool(self._result_path)
        choices = _choices(_DIRECTIONS[:2] if merge else _DIRECTIONS)
        for role, p in self.panels.items():
            p.table.stage_choices = choices
            if role != ROLE_BASE:
                p.save_btn.setVisible(not merge)
        self.refresh_read_only()

    def _save_tip(self, role: str) -> str:
        if role == ROLE_BASE and self._result_path:
            return ("병합 결과 저장 (Ctrl+S)\n"
                    f"병합 결과를 별도 파일로 저장합니다. 가운데 원본 파일은 변경되지 않습니다.\n{self._result_path}")
        return f"{_ROLE_NAME[role]} 파일에 병합 준비 내용을 저장합니다 (Ctrl+S)"

    def refresh_read_only(self):
        """세 패널의 '읽기 전용' 표시와 저장 버튼 툴팁을 지금 파일 속성으로 다시 맞춘다 — 비교를 열 때 · F5 ·
        저장 뒤 · 창이 다시 활성화될 때(P4V 에서 체크아웃하고 돌아온 경우. main_window 가 부른다)."""
        for role, p in self.panels.items():
            if self._result_path:
                # P4V 병합 — 세 입력은 쓰지 않는 임시 파일이라 대개 읽기 전용이다. 쓰는 결과 파일만 본다.
                ro = role == ROLE_BASE and is_read_only(self._result_path)
                p.read_only_label.setVisible(ro)
            else:
                ro = p.refresh_read_only()
            p.save_btn.setToolTip(self._save_tip(role) + (f"\n{READ_ONLY_HINT}" if ro else ""))

    # ── 세션(세 파일) ──────────────────────────────────────────────────────
    def _on_file_loaded(self, role: str, path: str):
        add_path_history(_HISTORY_SIDE[role], path)
        for p in self.panels.values():
            p.accept_typed()                 # 세 칸에 경로를 적고 한 칸에서만 Enter 를 눌러도 모두 연다
        self._start_session()

    def _refuse_folder(self, panel):
        panel.path_edit.setText(panel.get_path())        # 폴더 경로가 남으면 저장이 경로가 다르다며 멈춘다
        self.status.showMessage("3파일 비교에서는 폴더를 열 수 없습니다. 폴더는 [＋ 새 비교] 탭에서 비교하세요.")

    def _on_refresh_shortcut(self):
        if self.refresh_btn.isEnabled():
            self._run_refresh()

    def pending_cells(self) -> int:
        """저장하지 않은 병합 준비 칸 수 — 모든 대상 파일, 떠나 둔 시트 포함."""
        n = sum(len(st) for st, _mg in self._targets.values())
        if not n and self._carry is not None:          # 키를 바꿔 다시 비교하는 중 — 되살릴 것
            n = sum(len(v["staged"]) for v in self._carry.values())
        for s in self._sheet_cache.values():
            n += len(s["staged"]) + sum(len(st) for st, _mg in s.get("side", {}).values())
        return n

    def result_unsaved(self) -> bool:
        """P4V 병합(결과 파일 있음)인데 결과를 아직 한 번도 쓰지 않았다 — 닫으면 P4V 병합이 끝나지
        않는다(검수 tabs_loading-01).

        한 번 쓴 뒤에는 결과 파일이 있으므로 이 경고는 사실이 아니다. 그 뒤의 준비는 다른 탭처럼 '저장하지
        않은 병합 준비 N칸' 으로 묻는다(pending_cells). 예전엔 쓴 뒤 다시 바뀌어도 이 문구를 썼는데, 결과를
        저장한 뒤 F5 를 누르면 자동 병합 준비가 다시 걸려 이미 같은 내용이 든 결과 파일을 두고 'P4V 병합이
        끝나지 않습니다' 라고 했다(검수 보완 F1)."""
        return bool(self._result_path) and not self._result_saved

    def unmerged_unsaved(self) -> int:
        """저장한 파일에서 '병합 준비 취소'로 푼 칸 수 — 다음 저장 때 빠질 것인데 아직 쓰지 않았다.

        준비 칸(pending_cells)이 아니라서 예전엔 닫기·F5 가 묻지 않았다. P4V 결과를 저장한 뒤 병합을 풀고
        닫으면 사용자가 뺀 값이 결과 파일에 그대로 남은 채 P4V 로 돌아갔다(검수 보완 2회차 F1)."""
        return sum(self._unmerged_cells(role) for role in _ROLES)

    def _confirm_discard(self) -> bool:
        n = self.pending_cells()
        u = self.unmerged_unsaved()
        if not n and not u:
            return True
        if not n:
            return confirm.ask_discard(self, confirm.unmerged_text(u))
        return confirm.ask_discard(self, confirm.discard_text(n))

    def _confirm_new_files(self, kind: str = "file") -> bool:
        """경로칸 Enter·끌어 놓기·찾아보기로 새 파일을 넣기 전(FilePanel.load_guard).
        폴더는 이 화면이 받지 않으므로(안내만) 묻지 않는다."""
        if kind == "folder" or self._confirm_discard():
            return True
        self.status.showMessage(confirm.kept_text("파일 변경이", self.pending_cells()))
        return False

    def _run_refresh(self):
        # 다시 읽으면 결정이 사라진다 — 있으면 먼저 묻는다(검수 merge_save-05).
        if not self._confirm_discard():
            self.status.showMessage(confirm.kept_text("새로고침이", self.pending_cells()))
            return
        for p in self.panels.values():
            p.accept_typed()                 # Enter 를 누르지 않은 경로도 새로고침이 연다
            p.table._user_col_widths.clear()
            p.table._user_row_heights.clear()
        self._start_session()

    def _drop_template(self):
        if self._tmpdir:
            # 이 화면이 만든 폴더 하나만. 원본이 읽기 전용(P4V 체크아웃 전·%b 임시 파일)이어도
            # 사본은 쓰기 가능하게 만들지만, 혹시 남은 속성 때문에 폴더가 쌓이지 않게 한 번 더.
            shutil.rmtree(self._tmpdir, onerror=_rm_readonly)
        self._tmpdir = None
        self._template = ""
        self._snap = {}

    def _read_paths(self) -> tuple:
        """비교·저장이 **읽는** (왼쪽, 가운데, 오른쪽) — 세션을 열 때 떠 둔 사본, 없으면 원래 파일."""
        l, _b, r = self.paths()
        return (self._snap.get(ROLE_LEFT) or l, self._template, self._snap.get(ROLE_RIGHT) or r)

    def _out_path_of(self, role: str) -> str:
        """role 파일을 대상으로 저장할 때 쓰는 파일 — 가운데는 결과 파일이 있으면 그 파일."""
        if role == ROLE_BASE:
            return self.out_path()
        return self.paths()[_ROLE_POS[role]]

    def _clear_decisions(self):
        """모든 대상의 결정을 비운다. 모델이 **참조로** 들고 있으므로 새 객체로 갈지 않는다."""
        for st, mg in self._targets.values():
            st.clear()
            mg.clear()

    def _has_decisions(self) -> bool:
        return any(st or mg for st, mg in self._targets.values())

    def _forget_inflight(self):
        """진행 중인 읽기·비교 결과를 버리게 한다 — 시트·파일이 바뀐 뒤 늦게 도착한 옛 결과가
        지금 화면을 덮지 않도록(읽기는 ctx, 비교는 token 으로 거른다)."""
        self._diff_token += 1
        self._load_ctx = None
        self._computing = False
        self._loading = False
        # 키를 바꿔 다시 비교하던 중이었다면 그 결정 되살리기도 버린다 — 남겨 두면 다음에 도착하는
        # **다른 시트의** 비교에 같은 (파일 행, 파일 열) 좌표로 붙는다(검토 실측: 손대지 않은
        # 시트의 칸이 병합 준비돼 저장됨).
        self._carry = None

    def _busy(self) -> bool:
        return self._computing or self._saving_now()

    def _refuse_if_saving(self) -> bool:
        """저장이 도는 동안엔 결정·키·시트를 바꾸지 않는다 — 저장은 시작할 때의 결정으로 쓰는데,
        끝나면 그 사이에 바꾼 것까지 '병합됨'으로 표시해 파일과 화면이 갈라졌다(검토 실측)."""
        if self._saving_now():
            self.status.showMessage("저장 중입니다. 완료된 후 다시 시도하세요.")
            return True
        return False

    def _reset_session(self):
        self._forget_inflight()          # 날아오는 옛 결과는 버린다
        self._session += 1
        self._sheet_token += 1
        self._col_match = None
        self._col_meta3 = None
        self._matrix = []
        self._compared = False
        self._row_meta = []
        self._row_masks = []
        self._conf_masks = []
        self._clear_decisions()
        self._undo.clear()
        for role in _ROLES:
            self._saved[role] = {}
            self._lost[role] = set()
        self._saved_mode.clear()
        self._formula_only.clear()
        self._result_synced = False
        self._formulas.clear()
        self._forget_waiting_save()
        self._carry = None
        self._sheet_cache.clear()
        self._visited.clear()
        self._changed_sheets = None
        self._nav_pos = None
        self._sheet_counts.clear()
        self._pending_sheet_diff = None
        self._set_sheet_check("")
        self._open_conf.clear()
        self._sheet_in.clear()
        self._auto_risk = ""
        self._pending_risk = ""
        self._ambiguous = set()
        self._session_paths = None
        # 새 파일 — 앞 표의 키를 버린다. 같은 탭에 다른 표를 넣었을 때 앞 표의 B열이 남아, 기억이 없는
        # 새 표가 A열 대신 B열로 맞춰져 같은 ID 두 행이 저장됐다(검토 실측). 기억은 _on_loaded 에서
        # 다시 적용된다(F5 도 같다 — 사용자가 바꾼 키는 이미 기억돼 있다).
        self._key_row = 0
        self._key_col = 0
        self._key_base = 0
        self._key_auto = False
        for p in self.panels.values():
            p.table.set_key_col(0)
            p.table.set_key_row(self._key_row)
        self._excluded_cols.clear()
        self._clear_row_filter()
        self._clear_freeze()
        for p in self.panels.values():
            p.table.set_excluded_cols(self._excluded_cols)
        self.sheet_tabs.clear_changed()
        self._drop_sheet_notes()
        self._reset_compare_state()
        self._set_buttons_enabled(False)

    def _reset_compare_state(self):
        """표와 원본을 비운다 — 남기면 새 파일(시트) 아래에 앞 표가 보인다."""
        self._drop_value_notes()
        self._raw = ([], [], [])
        for p in self.panels.values():
            p.preview([])
        self._update_minimap()

    def _start_session(self):
        if self._save_in_flight:
            # 사본(_template)을 지우기 전에 저장이 끝나야 한다. 그 자리에서 기다리면 남은 저장
            # 시간 동안 화면이 멈춘다(검토 실측) — 저장이 끝나면 다시 연다.
            self._session_after_save = True
            self.status.showMessage("저장 중입니다. 완료되면 비교를 시작합니다.")
            return
        self._session_after_save = False
        self._reset_session()
        self.title_changed.emit()            # 세션이 없는 동안 paths() 는 방금 받아들인 경로다
        self.refresh_read_only()
        l, b, r = self._panel_paths()
        self.refresh_btn.setEnabled(bool(l or b or r))
        if not (l and b and r):
            self.status.end_progress(owner=self._read_owner)     # 비교하던 중이었으면 그 진행 막대가 남는다
            self.status.showMessage("왼쪽, 가운데(기준), 오른쪽 파일을 모두 선택하면 비교합니다.")
            return
        for role, path in zip((ROLE_LEFT, ROLE_BASE, ROLE_RIGHT), (l, b, r)):
            if not os.path.isfile(path):
                self._on_error(file_errors.not_a_file(path, f"{_ROLE_NAME[role]} 파일을"))
                return
        # 읽기 **전에** 뜬다 — 사본을 뜨는 사이에 바뀌어도 저장할 때 다르게 잡힌다(2파일과 같다)
        self._out_stats = {role: _stat(self._out_path_of(role)) for role in _ROLES}
        try:
            self._drop_template()
            self._tmpdir = tempfile.mkdtemp(prefix="em3_")
            self._template = os.path.join(self._tmpdir, "base" + os.path.splitext(b)[1])
            shutil.copyfile(b, self._template)     # 속성(읽기 전용)은 따라오지 않게
            os.chmod(self._template, stat.S_IWRITE | stat.S_IREAD)
        except OSError as e:
            self._drop_template()
            self._on_error(file_errors.read_failure(e, b, "가운데 파일을"))
            return
        # 양옆도 저장 대상이 될 수 있으면(보통의 3파일 비교 + 쓸 수 있는 형식) 가운데처럼 사본을 떠서
        # 그 사본과 비교하고 그 사본에서 결과를 만든다. 왼쪽에 저장한 뒤에도 비교 기준과 결정 좌표가
        # 그대로여야 다음 저장이 어긋나지 않는다(가운데 사본과 같은 이유). 그 밖에는 원래 파일을 읽는다.
        self._snap = {ROLE_LEFT: l, ROLE_BASE: self._template, ROLE_RIGHT: r}
        if not self._result_path:
            for role, path, stem in ((ROLE_LEFT, l, "left"), (ROLE_RIGHT, r, "right")):
                ext = os.path.splitext(path)[1]
                if ext.lower() not in _WRITABLE:
                    continue
                try:
                    copy = os.path.join(self._tmpdir, stem + ext)
                    shutil.copyfile(path, copy)
                    os.chmod(copy, stat.S_IWRITE | stat.S_IREAD)
                except OSError as e:
                    self._drop_template()
                    self._on_error(file_errors.read_failure(e, path, f"{_ROLE_NAME[role]} 파일을"))
                    return
                self._snap[role] = copy
        self._session_paths = (l, b, r)
        self._read_stats = tuple(map(_stat, self._read_paths()))
        self._rebuild_sheet_tabs()
        self._run_compare()

    def _rebuild_sheet_tabs(self):
        b = self.paths()[1]
        l, _t, r = self._read_paths()
        ln, bn, rn = list_sheet_names(l), list_sheet_names(self._template), list_sheet_names(r)
        names = list(bn)
        for n in ln + rn:
            if n not in names:
                names.append(n)
        self._sheet_in = {n: (n in ln, n in bn, n in rn) for n in names}
        if self._current_sheet in names:
            idx = names.index(self._current_sheet)
        else:
            idx = 0
            remembered = load_last_sheet(b)
            if remembered in names:
                idx = names.index(remembered)
            else:
                idx = next((i for i, n in enumerate(names) if not n.startswith("!")), 0)
        self._sheet_names = names
        self._current_sheet = names[idx] if names else None
        blocked = self.sheet_tabs.blockSignals(True)
        try:
            while self.sheet_tabs.count():
                self.sheet_tabs.removeTab(0)
            for n in names:
                self.sheet_tabs.addTab(n)
            if names:
                self.sheet_tabs.setCurrentIndex(idx)
        finally:
            self.sheet_tabs.blockSignals(blocked)
        self.sheet_tabs.setVisible(len(names) > 1)
        self._pending_sheet_diff = list(names) if len(names) > 1 else None
        self._set_sheet_check("busy" if len(names) > 1 else "")

    def _flush_sheet_diff(self):
        names, self._pending_sheet_diff = self._pending_sheet_diff, None
        if not names:
            return
        l, _b, r = self._read_paths()
        self._sheet_token += 1
        token = self._sheet_token
        w = Sheet3DiffWorker((l, self._template, r), names)
        connect_read(self, w, lambda: self._sheet_token == token,
                     lambda changed: self._on_sheet_diff_done(changed, token, names),
                     error=lambda _msg: self._set_sheet_check("failed"))
        self._sheet_worker = w
        self._set_sheet_check("busy")
        w.start(QThread.LowestPriority)

    def _on_sheet_diff_done(self, changed, token, names):
        if token != self._sheet_token:
            return
        self._changed_sheets = set(changed)
        self.sheet_tabs.set_changed_indices([i for i, n in enumerate(names) if n in changed])
        self._set_sheet_check("done")
        self._start_sheet_notes(changed)

    # ── 시트 ───────────────────────────────────────────────────────────────
    def _on_sheet_tab_changed(self, index: int):
        if not (0 <= index < len(self._sheet_names)):
            return
        name = self._sheet_names[index]
        if name == self._current_sheet:
            return
        if self._refuse_if_saving():
            blocked = self.sheet_tabs.blockSignals(True)
            try:
                if self._current_sheet in self._sheet_names:
                    self.sheet_tabs.setCurrentIndex(self._sheet_names.index(self._current_sheet))
            finally:
                self.sheet_tabs.blockSignals(blocked)
            return
        self._stash_sheet()
        if not self._count_holds():
            self._drop_sheet_count(self._current_sheet)
        self._forget_inflight()
        self._current_sheet = name
        save_last_sheet(self.panel_b.get_path(), name)
        snap = self._sheet_cache.pop(name, None)
        if snap is not None:
            self._restore_sheet(snap)
        else:
            self._run_compare()

    def _stash_sheet(self):
        """결정이 있는 시트는 떠날 때 상태째 둔다 — 저장은 모든 시트의 결정을 함께 쓴다."""
        # 저장한 결정을 모두 푼 시트도 둔다 — 저장한 칸 좌표(_saved)는 이 매트릭스 것이다.
        name = self._current_sheet
        if not self._matrix or not (self._has_decisions()
                                    or any(self._saved[r].get(name) for r in _ROLES)):
            self._sheet_cache.pop(name, None)
            return
        self._keep_nav_pos()
        # 키는 **지금 매트릭스를 만든 키**로 둔다. 키를 바꿔 다시 비교하는 중에 떠나면
        # _key_col 은 이미 새 키인데 매트릭스·결정은 옛 키 것이다(검토 실측).
        self._sheet_cache[name] = {
            "raw": self._raw, "key": self._matrix_key, "key_auto": self._key_auto,
            "excluded": set(self._excluded_cols), "col_match": self._matrix_col_match,
            "col_meta3": self._col_meta3, "matrix": self._matrix,
            "row_meta": self._row_meta, "row_masks": self._row_masks,
            "risk": self._auto_risk, "risk_note": self._risk_note,
            "ambiguous": self._ambiguous, "moved": self._moved,
            "conf_masks": self._conf_masks,
            "staged": dict(self._staged), "merged": dict(self._merged),
            # 왼쪽·오른쪽이 대상인 결정 {역할: (staged, merged)}
            "side": {role: (dict(self._targets[role][0]), dict(self._targets[role][1]))
                     for role in (ROLE_LEFT, ROLE_RIGHT)},
            "nav_pos": self._nav_pos, "notes": self._notes,
        }

    def _count_holds(self) -> bool:
        """지금 시트를 떠났다가 다시 열어도 변경된 셀 수가 같은가(탭 툴팁).
        다시 비교하는 중이면 화면의 수는 옛 키 것이다. 결정이 있어 둔 시트는 그대로 되살아나고, 나머지는 제외 열이
        풀린 채 기억해 둔 키로 연다 — 키는 가운데 파일의 열로 기억하므로 거기 없는 열은 다른 열로 열린다."""
        if self._computing or not self._matrix:
            return False
        if self._current_sheet in self._sheet_cache:
            return True
        cm, kc = self._col_match, self._key_col
        return not self._excluded_cols and not (cm and 0 <= kc < len(cm) and cm[kc][1] is None)

    def _restore_sheet(self, snap):
        self._drop_value_notes()
        self._notes = snap["notes"]
        self._raw = snap["raw"]
        self._key_col, self._key_row = snap["key"]
        self._matrix_key = snap["key"]
        self._key_auto = snap["key_auto"]
        self._matrix_col_match = snap["col_match"]
        # 자동 병합 위험·내용으로 짝지은 행도 그 매트릭스 것으로 — 안 되돌리면 막아 둔 자동
        # 병합이 어긋난 열로 돌았다(검토 실측).
        self._auto_risk = snap.get("risk", "")
        self._risk_note = snap["risk_note"]
        self._ambiguous = snap.get("ambiguous", set())
        self._moved = snap.get("moved", (0, 0))
        # 키 기준 열(가운데 파일의 몇 번째 열)도 이 시트 것으로 — 열을 위치로 맞춘 시트(cm 없음)에서 앞
        # 시트 값이 남으면, 키 행만 바꿔도 키 열이 앞 시트의 열 번호로 옮겨지고 그 틀린 키가 이 시트의
        # 기억으로 저장됐다(검토 실측).
        cm = self._matrix_col_match
        kc = self._key_col
        if cm and 0 <= kc < len(cm) and cm[kc][1] is not None:
            self._key_base = cm[kc][1]
        else:
            self._key_base = max(0, kc)
        self._excluded_cols.clear()
        self._excluded_cols.update(snap["excluded"])
        self._col_match = snap["col_match"]
        self._col_meta3 = snap["col_meta3"]
        self._matrix = snap["matrix"]
        self._compared = True
        self._nav_pos = snap["nav_pos"]    # 매트릭스가 그대로라 자리도 그대로
        self._row_meta = snap["row_meta"]
        self._row_masks = snap["row_masks"]
        self._conf_masks = snap["conf_masks"]
        self._clear_decisions()
        self._staged.update(snap["staged"])
        self._merged.update(snap["merged"])
        for role, (st, mg) in snap.get("side", {}).items():
            self._targets[role][0].update(st)
            self._targets[role][1].update(mg)
        self._undo.clear()
        for p in self.panels.values():
            p.table.set_key_col(self._key_col)
            p.table.set_key_row(self._key_row)
            p.table.set_excluded_cols(self._excluded_cols)
        self._refresh_tables()
        self._set_buttons_enabled(True)
        # 처음 열 때와 같은 안내 — 자동 병합 제외나 저절로 찾은 머리글 행을 시트를 옮겨 다녀도 알 수 있게
        summary, sheet_note = self._summary(), self._sheet_note()
        self._show_composed(lambda: summary + self._compare_notes(sheet_note))
        if self._notes is None:
            self._start_value_notes()      # 확인하기 전에 떠났던 시트

    def _sheets_to_write(self, role: str = ROLE_BASE, *, staged_only: bool = False) -> list:
        """role 파일에 쓸 [(시트, matrix, row_meta3, col_meta3, 결정)] — 모두 그 파일을 가운데에 둔
        모양이다(저장 엔진은 언제나 '가운데에 쓴다'). staged_only 면 아직 저장하지 않은 준비만."""
        out = []
        if self._matrix:
            p = self._persp(role)
            out.append((self._current_sheet, p.matrix, p.row_meta, p.col_meta,
                        {**({} if staged_only else p.merged), **p.staged}))
        for name, s in self._sheet_cache.items():
            if name == self._current_sheet:
                continue
            if role == ROLE_BASE:
                out.append((name, s["matrix"], s["row_meta"], s["col_meta3"],
                            {**({} if staged_only else s["merged"]), **s["staged"]}))
                continue
            st, mg = s.get("side", {}).get(role, ({}, {}))
            if st or mg:
                m, rm, cm = perspective(s["matrix"], s["row_meta"], s["col_meta3"],
                                        tuple(_ROLE_POS[x] for x in TARGET_PERM[role]))
                out.append((name, m, rm, cm, {**({} if staged_only else mg), **st}))
        return out

    def _persp(self, role: str = ROLE_BASE) -> _Persp:
        """지금 시트를 role 파일이 가운데인 모양으로 — 가운데면 매트릭스 그대로, 양옆이면 한 번
        만들어 두고 매트릭스가 바뀔 때까지 다시 쓴다."""
        st, mg = self._targets[role]
        if role == ROLE_BASE:
            return _Persp(role, self._matrix, self._row_meta, self._col_meta3, st, mg,
                          self._presence())
        hit = self._persp_cache.get(role)
        if hit is None or hit[0] is not self._matrix:
            perm = tuple(_ROLE_POS[x] for x in TARGET_PERM[role])
            hit = (self._matrix, perspective(self._matrix, self._row_meta, self._col_meta3, perm))
            self._persp_cache[role] = hit
        m, rm, cm = hit[1]
        here = self._presence()
        presence = tuple(here[_ROLE_POS[x]] for x in TARGET_PERM[role])
        return _Persp(role, m, rm, cm, st, mg, presence)

    # ── 비교 ───────────────────────────────────────────────────────────────
    def _run_compare(self):
        l, _b, r = self._read_paths()
        if not self._template:
            return
        self._set_buttons_enabled(False)
        self._drop_value_notes()
        self._matrix = []
        self._compared = False
        self._row_meta = []
        self._row_masks = []
        self._conf_masks = []
        self._nav_pos = None
        self._clear_decisions()
        self._undo.clear()
        self._excluded_cols.clear()
        # 옛 시트의 원본·열 맞춤도 비운다 — 읽는 동안 키를 바꾸면 옛 시트 데이터로 다시 비교해
        # 새 시트 탭 아래에 옛 시트를 '비교 완료'로 보여 줬다(검토 실측).
        self._raw = ([], [], [])
        self._col_match = None
        for p in self.panels.values():
            p.table.set_excluded_cols(self._excluded_cols)
        self._computing = True
        self._loading = True
        self._read_message("파일을 불러오는 중...")
        paths = (l, self._template, r)
        ctx = (paths, self._current_sheet)
        self._load_ctx = ctx
        self._diff_token += 1
        w = Load3Worker(paths, self._current_sheet, shown=self._session_paths)
        connect_read(self, w, lambda: self._load_worker is w and self._load_ctx == ctx,
                     lambda a, b, c: self._on_loaded(a, b, c, ctx),
                     error=self._on_error, progress=self._read_message)
        self._load_worker = w
        w.start()

    def _read_message(self, message):
        self.status.showMessage(message, owner=self._read_owner)

    def _on_loaded(self, left, base, right, ctx):
        if ctx != self._load_ctx:
            return                         # 그 사이 파일·시트가 바뀌었다
        self._loading = False
        self._raw = (left, base, right)
        ncols = max((len(row) for d in self._raw for row in d), default=0)
        nrows = max(len(d) for d in self._raw)
        if self._key_col >= 0 and ncols and self._key_col >= ncols:
            self._key_col = 0
            for p in self.panels.values():
                p.table.set_key_col(0)
        if self._key_row > 0 and nrows and self._key_row >= nrows:
            self._key_row = 0
            for p in self.panels.values():
                p.table.set_key_row(0)
        self._apply_remembered_key(nrows)
        self._col_match = match_columns3(left, base, right, self._key_row)
        self._follow_key_column()
        self._start_diff("load")

    def _key_memory_paths(self) -> list:
        """키를 기억해 두는 파일 — 결과(P4V %r 은 작업 공간의 실제 파일), 가운데, 왼쪽, 오른쪽 순."""
        l, b, r = self.paths()
        return [p for p in (self._result_path, b, l, r) if p]

    def _apply_remembered_key(self, nrows: int):
        """기억해 둔 키를 적용한다 — **시트별 기억**이 먼저, 없으면 A열.

        파일 단위 기억(2파일이 남긴 것)은 시트를 가리지 않는다. 한 시트의 키 이름(ItemID)이 다른 시트에
        외래 키 열로 있으면 그 열이 키가 됐고, 이름이 없으면 번호(B)로 따라가 엉뚱한 열이 키가 됐다 —
        3파일은 P4V 첫 방문에 자동 병합을 걸어 같은 ID 두 행이 저장됐다(검토 실측). 그래서 파일 단위
        기억은 **시트가 하나뿐인 파일**에서만 쓴다(그때는 어느 시트 것인지 헷갈릴 일이 없다).
        시트 안에서는 이름이 먼저다 — 열이 끼어 자리가 바뀌어도 따라간다. 이름을 못 찾으면 번호."""
        sheet = self._current_sheet
        mem = None
        for p in self._key_memory_paths():
            mem = load_sheet_key(p, sheet)
            if mem is not None:
                break
        if mem is None and len(self._sheet_names) <= 1:
            for p in self._key_memory_paths():
                kk = load_last_key(p)
                if kk is not None:
                    mem = (kk[0], kk[1], load_last_key_name(p) or "")
                    break
        found_none = mem is None
        if found_none:
            # 기억이 없는 시트는 1행·A열로 — 앞 시트의 키 행이 남으면 첫 데이터 행을 머리글로 써서 열을
            # 맞췄고, 한쪽이 열 하나만 끼워도 P4V 자동 병합이 열을 한 칸씩 밀어 썼다(검토 실측). 앞 시트에서
            # 고른 '행 순서'도 넘어오지 않게 한다.
            # 제목 줄 아래에 머리글이 있으면 그 행으로 연다(기억하지 않고 읽을 때마다 다시 찾는다).
            kr, kb = auto_key3(*self._raw)
            mem = (kr, kb, "")
        kr, kc, name = mem
        self._key_auto = found_none and kr > 0
        kr = kr if 0 <= kr < max(1, nrows) else 0
        if kr != self._key_row:
            self._key_row = kr
            for pn in self.panels.values():
                pn.table.set_key_row(kr)
        want_col = -1 if kc < 0 else 0     # 실제 화면 열은 _follow_key_column 이 가운데 열로 맞춘다
        if want_col != self._key_col:
            self._key_col = want_col
            for pn in self.panels.values():
                pn.table.set_key_col(want_col)
        base = self._raw[1]
        head = [name_text(v) for v in base[self._key_row]] if self._key_row < len(base) else []
        if name and name in head:
            # 같은 이름의 열이 여럿이면 기억한 자리가 먼저다
            self._key_base = kc if 0 <= kc < len(head) and head[kc] == name else head.index(name)
        else:
            self._key_base = max(0, kc)

    def _remember_key(self):
        """사용자가 고른 키를 결과·가운데 파일의 **이 시트**에 기억한다(이름 + 가운데 파일 열 번호).
        2파일의 파일 단위 기억은 건드리지 않는다 — 3파일에서 고른 키가 2파일 동작을 바꾸지 않게."""
        base = self._raw[1]
        kr, kb = self._key_row, self._key_base
        name = ""
        self._key_auto = False
        if self._key_col >= 0 and kr < len(base) and 0 <= kb < len(base[kr]):
            name = name_text(base[kr][kb])
        l, b, r = self.paths()
        for p in {self._result_path, b} - {""}:
            save_sheet_key(p, self._current_sheet, kr, kb if self._key_col >= 0 else -1, name)

    def _follow_key_column(self):
        """키 열을 **가운데 파일의 같은 열**로 맞춘다. 한쪽이 키 열 앞에 열을 끼우면 화면 열 번호가
        밀려, 화면 0열이 한쪽에만 있는 새 열이 된다 — 그대로 두면 위치 기준으로 떨어져 파일마다
        다른 열을 키로 써서 자동 병합이 진짜 행을 지운다(검토 실측). 2파일의 '키 이름 기억'과
        같은 일을 가운데 파일 열 번호로 한다."""
        cm = self._col_match
        if self._key_col < 0:
            return
        if not cm:
            # 열을 위치로 맞추는 표(머리글 가운데 빈 칸 등) — 화면 열이 곧 가운데 파일 열이다. 여기서
            # 그냥 돌아가면 기억한 키(B열)를 무시하고 A열로 비교했다(검토 실측).
            width = max((len(r) for r in self._raw[1]), default=0)
            if 0 <= self._key_base < width and self._key_base != self._key_col:
                self._key_col = self._key_base
                for p in self.panels.values():
                    p.table.set_key_col(self._key_base)
            return
        want = next((c for c, t in enumerate(cm) if t[1] == self._key_base), None)
        if want is not None and want != self._key_col:
            self._key_col = want
            for p in self.panels.values():
                p.table.set_key_col(want)

    def _start_diff(self, mode: str):
        self._computing = True
        self._drop_value_notes()
        self._formula_only.pop(self._current_sheet, None)
        self._read_message("비교하는 중...")
        self.status.begin_busy(owner=self._read_owner)
        self._diff_token += 1
        cm3 = usable_col_meta3(self._col_match, self._key_col)
        # JSON 의 표 밖 항목은 경로를 키 열에 보인다(2파일과 같다)
        keys = cm3[self._key_col] if cm3 else (max(self._key_col, 0),) * 3
        self._raw = tuple(with_extra_keys(d, c) for d, c in zip(self._raw, keys))
        self._pending_risk = self._risk_of(cm3)
        w = Diff3Worker(*self._raw, self._key_col, self._key_row, self._excluded_cols,
                        self._diff_token, mode, cm3,
                        [i for i in (0, 2) if self._presence()[i]])
        token = self._diff_token
        connect_read(self, w, lambda: self._diff_token == token, self._on_diff_ready,
                     error=self._on_error)
        self._diff_worker = w
        w.start()

    def _risk_of(self, cm3) -> str:
        """이 비교로 자동 병합을 해도 되나 — 안 되면 그 이유.

        열을 위치로 맞추면(이름으로 못 맞췄거나 키 열이 한쪽에 없음) 한쪽이 열 하나만 끼워도 오른쪽
        열이 모두 밀린 채 '한쪽만 바뀜'이 된다. 행 순서로 맞추면 한쪽이 행 하나만 끼워도 아래가
        모두 밀린다. 그때 자동 병합은 값을 엉뚱한 열·행에 쓴다(검토 실측) — 사람이 보고 고르게 한다.
        이름 없는 꼬리 열의 구성이 다르거나(1행이 제목 한 칸), 머리글로 맞춘 열이 데이터와 어긋나거나(머리글
        행이 없는 파일), 키가 순번인데 한쪽이 행을 끼우고 다시 매겼을 때도 같다. 마지막 것은 행이 많으면 오래
        걸려 비교 워커가 본다(_on_diff_ready 의 renumbered).
        """
        kr = self._key_row
        # 그 시트가 아예 없는 파일은 뺀다 — 그쪽은 어차피 병합 출처로 쓰지 않는다(_Persp.blocked).
        here = [d if there else [] for d, there in zip(self._raw, self._presence())]
        present = [d for d in here if d]
        left, base, right = here
        if cm3 is None:
            heads = set()
            for d in present:
                h = list(d[kr]) if kr < len(d) else []
                while h and h[-1] == "":
                    h.pop()
                heads.add(tuple(h))
            if len(heads) > 1:
                return _RISK_HEADS
            # 키 행이 빈 줄이거나 제목 한 칸이면 머리글은 같아 보인다 — 위치로 맞춘 열이 밀렸을 수 있다
            if any(columns_may_shift(base, d, kr) for d in (left, right)):
                return _RISK_TAIL
        else:
            if any(unnamed_tail_differs(base, d, kr) for d in (left, right)):
                return _RISK_TAIL
            if any(column_doubt(base, d, kr) for d in (left, right)):
                return _RISK_COLS
        if self._key_col < 0:
            # 행 수가 같아도 한쪽이 행을 하나 끼우고 하나 지우면 그 사이가 모두 밀린다 — 다른 시트에서
            # 고른 행 순서가 이어져 P4V 자동 병합이 다른 행에 썼다(검토 실측). 행 순서는 사람이 본다.
            return _RISK_ORDER
        return ""

    def _on_diff_ready(self, token, matrix, row_meta, col_meta, masks, cmasks, _changed,
                       dropped, mode, ambiguous=None, renumbered=False):
        if token != self._diff_token:
            return
        self._computing = False
        self._compared = True
        self.status.end_progress(owner=self._read_owner)
        self._matrix, self._row_meta, self._col_meta3 = matrix, row_meta, col_meta
        self._nav_pos = None               # 키를 바꾸면 같은 (행, 열) 이 다른 칸이다
        self._row_masks, self._conf_masks = masks, cmasks
        # 이 매트릭스의 위험 — 결과가 도착해야 확정
        self._auto_risk = self._pending_risk or (_RISK_NUMBERS if renumbered else "")
        self._ambiguous = set(ambiguous or ())
        # 왼쪽 · 오른쪽이 순서만 바꾼 행 수 — 결과는 가운데 순서를 따르므로 그 이동은 저장되지 않는다(저장 확인)
        self._moved = tuple(moved_rows(row_meta, self._key_row, 1, i) for i in (0, 2))
        self._matrix_key = (self._key_col, self._key_row)
        self._matrix_col_match = self._col_match
        note = self._apply_carry() if self._carry is not None else ""
        self._refresh_tables()
        note += self._sheet_note()
        ready = tail = ""
        if mode == "load":
            first = self._current_sheet not in self._visited
            self._visited.add(self._current_sheet)
            if self._auto_on_load and first and not self._auto_risk:
                plan = auto_merge_plan(matrix, row_meta, self._ambiguous)
                n, skipped = self._stage_plan(plan, undo=False)
                if n:
                    ready = f"  | 충돌 없는 변경 셀 {n}개 자동 병합 준비됨"
                if skipped:
                    tail = f"  | 병합할 수 없는 셀 {skipped}개"
            if self.diff_only_btn.isChecked():
                self._apply_diff_filter()
            else:
                self.diff_only_btn.setChecked(True)
        self._set_buttons_enabled(True)
        self._risk_note = f"  | ⚠ {self._auto_risk}(자동 병합 제외)" if self._auto_risk else ""
        if dropped:
            self._risk_note += f"  | ⚠ 키가 중복되거나 비어 있는 행 {dropped}개는 내용 기준으로 비교함(자동 병합 제외)"
        summary, cells = self._summary(), dict(self._staged) if ready else {}

        def compose():
            effects = self._effects_note(ROLE_BASE, cells) if ready else ""
            return summary + self._compare_notes(note + ready + effects + tail)
        if ready:
            self._show_prepared(compose)
        else:
            self._show_composed(compose)
        self._start_value_notes()
        self._flush_sheet_diff()
        self._focus_grid()

    def _compare_notes(self, extra: str) -> str:
        """비교 상태바에서 요약 뒤에 붙일 안내 전부 — 순서는 2파일과 같다. extra 는 방금 한 일."""
        return order_notes(self._risk_note, self._uncached_label(), extra, self._value_note,
                           self._header_note(), self._excluded_cols_label(), self._decode_notes_label(),
                           self._size_note())

    def _header_note(self) -> str:
        return auto_header_note(self._key_row) if self._key_auto else ""

    def _decode_notes_label(self) -> str:
        """CSV · JSON 을 읽은 방법 안내(2파일과 같다). 가운데는 사본을 읽으므로 파일 이름 대신 자리로 적는다."""
        names = [_ROLE_NAME[role] for role in _ROLES]
        notes = [delimiter_note(*self._raw, names=names), json_section_note(*self._raw, names=names),
                 *(text_decode_note(p, f"{n} 파일") for p, n in zip(self._read_paths(), names))]
        return "".join(f"  | {n}" for n in notes if n)

    def _uncached_label(self) -> str:
        """계산 결과가 저장되지 않은 수식 안내(2파일과 같다) — 읽을 때 세어 둔 것만 본다."""
        return uncached_note([(_ROLE_NAME[role],
                               len(uncached_formulas(p, self._current_sheet, scan=False)))
                              for role, p in zip(_ROLES, self._read_paths()) if p])

    def _count_open(self) -> tuple:
        """저장 확인용 — (고르지 않은 충돌, 고르지 않은 변경, 그중 어느 쪽에서도 병합할 수 없는 칸,
        끝에 붙는 새 행, 바꾼 행 순서, 가운데에 없는 열 [(이름, 어느 쪽, 들어가지 않는 칸 수)]).
        제외 열도 센다(결과에선 그 칸도 가운데 값으로 남는다)."""
        conf = other = stuck = 0
        cm = self._col_meta3
        no_col: dict = {}
        # 새 행(가운데에 없는 행)은 결과에서 시트 끝에 붙는다 — 화면에서 그 뒤에 가운데 행이 있으면
        # 제자리가 아니다(검토 실측: theirs 가 중간에 넣은 행이 끝으로 감).
        last_b = max((r for r, m in enumerate(self._row_meta) if m[1] is not None), default=-1)
        misplaced = sum(1 for r in range(min(last_b, len(self._row_meta)))
                        if self._row_meta[r][1] is None
                        and any(self._decision_of((r, c)) for c in range(len(self._matrix[r]))))
        for r, m in enumerate(self._row_masks):
            c = 0
            while m:
                if m & 1 and (r, c) not in self._staged and (r, c) not in self._merged:
                    if self._matrix[r][c][0] == S3_CONFLICT:
                        conf += 1
                    else:
                        other += 1
                        if self._auto_src(r, c) is None:
                            stuck += 1
                    if cm and c < len(cm) and cm[c][1] is None:
                        no_col[c] = no_col.get(c, 0) + 1
                m >>= 1
                c += 1
        return (conf, other, stuck, misplaced, sum(self._moved),
                [self._column_label(c) + (n,) for c, n in sorted(no_col.items())])

    def _column_label(self, c: int) -> tuple:
        """가운데에 없는 열 → (열 이름, 어느 쪽 열인지). 머리글이 비었으면 그 파일의 열 문자."""
        meta = self._col_meta3[c]
        sides = [(i, w) for i, w in ((0, "왼쪽"), (2, "오른쪽")) if meta[i] is not None]
        cell = self._matrix[self._matrix_key[1]][c]
        name = next((cell[i + 1].strip() for i, _w in sides if cell[i + 1].strip()), "")
        return (name or f"{get_column_letter(meta[sides[0][0]] + 1)}열",
                "·".join(w for _i, w in sides))

    def _count_conflicts(self, keep: int):
        conf = open_conf = 0
        for r, m in enumerate(self._conf_masks):
            m &= keep
            c = 0
            while m:
                if m & 1:
                    conf += 1
                    if (r, c) not in self._staged and (r, c) not in self._merged:
                        open_conf += 1
                m >>= 1
                c += 1
        return conf, open_conf

    def _count_changed(self) -> int:
        return count_changed_masked(self._row_masks, self._keep_mask())

    def _summary(self, head: str = "비교 완료: ") -> str:
        keep = self._keep_mask()
        conf, open_conf = self._count_conflicts(keep)
        if self._matrix:
            self._open_conf[self._current_sheet] = self._count_open()
        return (f"{head}{self._change_counts().text()}  | 충돌 {conf}"
                f"(미해결 {open_conf}) · 병합 준비 {sum(len(st) for st, _m in self._targets.values())}"
                f" · 병합됨 {sum(len(mg) for _s, mg in self._targets.values())}")

    def _presence(self) -> tuple:
        """지금 시트가 (왼쪽, 가운데, 오른쪽) 파일에 있나. 시트가 없는 형식(CSV 등)은 모두 참."""
        return self._sheet_in.get(self._current_sheet, (True, True, True))

    def _sheet_note(self) -> str:
        pl, pb, pr = self._presence()
        if not pb:
            return "  | 가운데 파일에 없는 시트(병합할 수 없음)"
        gone = [n for n, here in (("왼쪽", pl), ("오른쪽", pr)) if not here]
        if gone:
            return (f"  | {'·'.join(gone)} 파일에 없는 시트"
                    "(가운데 파일의 내용 유지)")
        return ""

    # ── 키 · 제외 ──────────────────────────────────────────────────────────
    def _col_ids(self) -> list:
        """화면 열 → (왼쪽, 가운데, 오른쪽 파일 열). 위치 기준이면 (c, c, c) — 이름 기준과
        같은 꼴이어야 키를 바꿔 위치 기준으로 넘어가도 같은 열을 같은 열로 알아본다."""
        cm = self._col_meta3
        if cm:
            return [tuple(t) for t in cm]
        return [(c, c, c) for c in range(len(self._matrix[0]) if self._matrix else 0)]

    def _cell_ident(self, r, c, col_ids):
        return (tuple(self._row_meta[r]), col_ids[c] if c < len(col_ids) else None)

    def _capture_carry(self):
        if not self._matrix:
            return None
        ids = self._col_ids()

        def ident(d):
            return [(self._cell_ident(r, c, ids), v) for (r, c), v in d.items()]
        out = {}
        for role, (st, mg) in self._targets.items():
            p = self._persp(role) if st or mg else None
            owners = {r: p.row_owner(r) for r in {k[0] for k in [*st, *mg]}} if p else {}
            out[role] = {"staged": ident(st), "merged": ident(mg),
                         "saved": ident(self._saved[role].get(self._current_sheet, {})),
                         # 한 파일에서 행째로 가져온 새 행 — 되살릴 때도 그 파일 값으로만 채운다
                         "owners": {tuple(self._row_meta[r]): d for r, d in owners.items() if d}}
        return out

    def _apply_carry(self) -> str:
        """키를 바꿔 다시 비교한 뒤 결정을 (파일 행 번호, 파일 열 번호)로 다시 찾아 건다.
        새 키로 행이 다르게 짝지어져 못 찾은 결정은 풀고 알린다 — 병합이 풀리면 다음 저장
        결과에서도 빠지므로 저장 대기로 둔다. 대상 파일마다 따로 한다."""
        carry, self._carry = self._carry, None
        rows = {tuple(m): r for r, m in enumerate(self._row_meta)}
        cols = {t: c for c, t in enumerate(self._col_ids())}
        lost_merged = lost = n_filled = 0

        def find(rid, cid):
            r, c = rows.get(rid), cols.get(cid)
            return None if (r is None or c is None or self._matrix[r][c][0] == S3_SAME) else (r, c)
        for role, kinds in carry.items():
            st, mg = self._targets[role]
            for kind, target in (("staged", st), ("merged", mg)):
                target.clear()
                for (rid, cid), d in kinds[kind]:
                    k = find(rid, cid)
                    if k is None:
                        lost += 1
                        lost_merged += kind == "merged"
                        continue
                    target[k] = d
            # 저장한 결정도 새 좌표로 — 못 찾은 칸은 결과 파일에 남아 있으니 '푼 병합' 으로 세어 닫기·F5 가
            # 묻게 한다(검수 보완 3회차 F1). 새 매트릭스에 그 칸이 없으므로 옛 식별자로 둔다.
            saved = {}
            for (rid, cid), d in kinds["saved"]:
                k = find(rid, cid)
                if k is None:
                    self._lost[role].add((self._current_sheet, rid, cid))
                else:
                    saved[k] = d
            if saved or self._current_sheet in self._saved[role]:
                self._saved[role][self._current_sheet] = saved
        for role, kinds in carry.items():
            st, mg = self._targets[role]
            if not (st or mg):
                continue
            # 되살린 결정이 행의 일부만 덮으면(못 찾은 열이 있으면) 행째로 맞춘다 — 삭제 행이 반쪽만
            # 걸리면 키 없는 행이 저장됐다(검토 실측).
            owners = {rows[rid]: d for rid, d in kinds["owners"].items() if rid in rows}
            filled = self._persp(role).complete_rows(
                {k[0] for k in [*st, *mg]}, owners, leave_conflicts=bool(self._result_path))
            # 채울 칸이 다른 결정에 물려 있으면 그 행의 결정을 행째 푼다 — 준비할 때와 같은 규칙이다.
            stuck = {k[0] for k, d in filled.items() if self._crossed(k, role, src_role(role, d))}
            for k in [k for k in [*st, *mg] if k[0] in stuck]:
                lost += 1
                lost_merged += k in mg
                st.pop(k, None)
                mg.pop(k, None)
            for k, d in filled.items():
                if k[0] not in stuck:
                    self._put(role, k, d)
                    n_filled += 1
        if not lost:
            return f"  | 같은 행의 셀 {n_filled}개 병합 준비에 추가됨" if n_filled else ""
        return (f"  | 새 키에서 찾을 수 없는 병합 항목 {lost}개 해제됨"
                + ("(다음 저장 시 파일에 반영됨)" if lost_merged else ""))

    def _refuse_if_loading(self) -> bool:
        if self._loading:
            self.status.showMessage("시트를 불러오는 중입니다. 완료된 후 키를 변경하세요.")
            return True
        return False

    def _on_key_col_changed(self, col: int):
        if col == self._key_col or self._refuse_if_saving() or self._refuse_if_loading():
            return
        if self._carry is None:          # 이미 다시 비교 중이면 처음 잡은 것을 그대로 쓴다
            self._carry = self._capture_carry()
        self._key_col = col
        cm = self._col_match
        self._key_base = (cm[col][1] if (cm and 0 <= col < len(cm) and cm[col][1] is not None)
                          else col)
        self._remember_key()
        self._excluded_cols.clear()        # 위치 기준으로 바뀌면 같은 번호가 다른 열이 된다
        for p in self.panels.values():
            p.table.set_key_col(col)
            p.table.set_excluded_cols(self._excluded_cols)
        self._undo.clear()
        self._set_buttons_enabled(False)
        # 첫 비교가 아직 안 끝났으면(읽은 직후) 그 비교를 대신한다 — 'load' 로 돌려야 처음 여는
        # 시트의 자동 병합 준비·필터가 걸린다.
        self._start_diff("recompute" if self._matrix else "load")

    def _on_key_row_changed(self, row: int):
        if row == self._key_row or self._refuse_if_saving() or self._refuse_if_loading():
            return
        if self._carry is None:
            self._carry = self._capture_carry()
        self._key_row = row
        self._excluded_cols.clear()
        for p in self.panels.values():
            p.table.set_key_row(row)
            p.table.set_excluded_cols(self._excluded_cols)
        self._col_match = match_columns3(*self._raw, row)
        self._follow_key_column()
        self._remember_key()
        self._undo.clear()
        self._set_buttons_enabled(False)
        # 첫 비교가 아직 안 끝났으면(읽은 직후) 그 비교를 대신한다 — 'load' 로 돌려야 처음 여는
        # 시트의 자동 병합 준비·필터가 걸린다.
        self._start_diff("recompute" if self._matrix else "load")

    def _on_columns_exclude_set(self, cols: list, exclude: bool):
        if exclude:
            self._excluded_cols.update(c for c in cols if c != self._key_col)
        else:
            self._excluded_cols.difference_update(cols)
        for p in self.panels.values():
            p.table.set_excluded_cols(self._excluded_cols)
        self._silent_clear_selection()
        self._apply_diff_filter()
        excl = ", ".join(get_column_letter(c + 1) for c in sorted(self._excluded_cols))
        self.status.showMessage(self._summary(f"비교 제외 열: {excl or '없음'}  | "))

    # ── 표 갱신 · 필터 ─────────────────────────────────────────────────────
    def _refresh_tables(self):
        for p in self.panels.values():
            p.populate(self._matrix, self._merged, self._staged, self._row_meta,
                       self._excluded_cols, self._col_meta3)
        self._apply_diff_filter()

    def _notify(self, cells):
        for p in self.panels.values():
            p.table.model().notify_cells(cells)

    def _keep_mask(self) -> int:
        return keep_mask(len(self._matrix[0]) if self._matrix else 0, self._excluded_cols)

    def _toggle_diff_only_shortcut(self):
        if self.diff_only_btn.isEnabled():
            self.diff_only_btn.setChecked(not self.diff_only_btn.isChecked())

    def _on_diff_only_toggled(self, checked: bool):
        self._diff_only = checked
        self._apply_diff_filter()

    def _apply_diff_filter(self):
        """2파일 _apply_diff_filter 와 같은 규칙. 결정이 걸린 칸은 언제나 바뀐 칸이라
        (저장해도 비교 기준이 그대로) 병합한 행이 필터에 숨는 일이 없다."""
        self._drop_stops()
        if not self._matrix:
            self._update_minimap()
            self._refresh_freeze()
            return
        self._note_sheet_count()
        self._sync_value_notes()
        desired = set(range(min(self._key_row + 1, len(self._matrix))))
        if self._diff_only:
            keep, noted = self._keep_mask(), self._note_rows()
            for r, m in enumerate(self._row_masks):
                if r > self._key_row and not (m & keep) and r not in noted:
                    desired.add(r)
        flipped = {}
        for role, p in self.panels.items():
            tbl = p.table
            changed = []
            flipped[role] = changed
            tbl._applying_sizes = True
            prev_upd = tbl.updatesEnabled()
            tbl.setUpdatesEnabled(False)
            prev_mode = tbl.verticalScrollMode()
            tbl.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)   # 대량 숨김 O(R²) 방지
            try:
                for r in range(tbl.rowCount()):
                    want = r in desired
                    if tbl.isRowHidden(r) != want:
                        tbl.setRowHidden(r, want)
                        changed.append(r)
            finally:
                tbl.setVerticalScrollMode(prev_mode)
                tbl._applying_sizes = False
                tbl.setUpdatesEnabled(prev_upd)
        self._update_minimap()
        self._refresh_freeze(flipped)

    def _clear_row_filter(self):
        for p in self.panels.values():
            tbl = p.table
            tbl._applying_sizes = True
            prev_mode = tbl.verticalScrollMode()
            tbl.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
            try:
                for r in range(tbl.rowCount()):
                    if tbl.isRowHidden(r):
                        tbl.setRowHidden(r, False)
            finally:
                tbl.setVerticalScrollMode(prev_mode)
                tbl._applying_sizes = False

    def _refresh_freeze(self, changed_rows=None):
        for role, fc in getattr(self, "_freeze", {}).items():
            fc.refresh(None if changed_rows is None else changed_rows.get(role, ()))

    def _clear_freeze(self):
        for fc in getattr(self, "_freeze", {}).values():
            fc.clear()

    def _update_minimap(self):
        row_ratios, col_ratios = [], []
        if self._matrix:
            keep = self._keep_mask()
            hidden = self.panel_b.table.isRowHidden
            visible = [r for r in range(len(self._matrix)) if not hidden(r)]
            n = len(visible)
            colmask = 0
            for vi, r in enumerate(visible):
                m = self._row_masks[r] & keep
                if m:
                    colmask |= m
                    row_ratios.append(0.0 if n == 1 else vi / (n - 1))
            total = len(self._matrix[0])
            c = 0
            while colmask:
                if colmask & 1:
                    col_ratios.append(0.0 if total == 1 else c / (total - 1))
                colmask >>= 1
                c += 1
        for p in self.panels.values():
            v, h = p.table.verticalScrollBar(), p.table.horizontalScrollBar()
            if isinstance(v, MinimapScrollBar):
                v.set_change_ratios(row_ratios)
            if isinstance(h, MinimapScrollBar):
                h.set_change_ratios(col_ratios)

    # ── 동기화 ─────────────────────────────────────────────────────────────
    def _mirror_scroll(self, src, orient: str, value: int):
        if self._syncing_scroll:
            return
        self._syncing_scroll = True
        try:
            for p in self.panels.values():
                if p.table is not src:
                    bar = (p.table.horizontalScrollBar() if orient == "h"
                           else p.table.verticalScrollBar())
                    bar.setValue(value)
        finally:
            self._syncing_scroll = False

    def _sync_selection(self, src_panel):
        src = src_panel.table
        if self._syncing_selection or src._populating or getattr(src, "_drag_selecting", False):
            return
        self._syncing_selection = True
        try:
            for p in self.panels.values():
                if p is not src_panel and not p.table._populating:
                    p.table.mirror_selection_from(src)
                    p._sync_cell_edit()
        finally:
            self._syncing_selection = False

    def _sync_splitter(self, src_panel):
        if self._syncing_split:
            return
        self._syncing_split = True
        try:
            for p in self.panels.values():
                if p is not src_panel:
                    p.v_split.setSizes(src_panel.v_split.sizes())
        finally:
            self._syncing_split = False

    def _silent_clear_selection(self):
        self._keep_nav_pos()             # 다음/이전 변경 · 충돌은 서 있던 칸에서 이어 간다
        for p in self.panels.values():
            tbl = p.table
            tbl._populating = True
            try:
                tbl.clearSelection()
                sm = tbl.selectionModel()
                if sm is not None:
                    sm.clearCurrentIndex()
            finally:
                tbl._populating = False
            p._selected_cell = None
            p.cell_edit.clear()
            p.cell_edit.setEnabled(False)

    def on_tab_shown(self):
        """MainWindow 가 이 탭을 앞에 놓을 때 — 뒤에 있는 동안 비교가 끝나 미뤄 둔 포커스를 옮긴다."""
        if getattr(self, "_focus_when_shown", False):
            self._focus_when_shown = False
            self.panel_b.table.setFocus()

    def _focus_grid(self):
        self._focus_when_shown = False
        fw = self.focusWidget()
        if fw is not None:
            if fw is self.find_edit:
                return                   # 찾을 내용을 치는 중 — 포커스를 뺏지 않는다(2파일과 같음)
            for p in self.panels.values():
                if p.cell_edit is fw or p.cell_edit.isAncestorOf(fw):
                    return
                if fw is p.path_edit and p.typed_path() != p.get_path():
                    return               # 새 경로를 적는 중 — 이미 연 경로면 표로 옮긴다(2파일과 같음)
        self._focus_when_shown = self.isHidden()      # 뒤에 있는 탭이면 미룬다(2파일과 같음)
        if not self._focus_when_shown:
            self.panel_b.table.setFocus()

    # ── 찾기(2파일과 같은 동작) ────────────────────────────────────────────
    def _focus_find(self):
        """Ctrl+F — 찾기 입력란 포커스 + 전체 선택."""
        if self.find_edit.isEnabled():
            self.find_edit.setFocus()
            self.find_edit.selectAll()

    def _iter_find_matches(self, match):
        """검색어와 맞는 (r, c) 를 행 우선 순서로. **화면에 보이는 글자**로 판정한다 — 세 패널 중
        하나라도 맞으면 그 칸이고, 숨은 행·검사 제외 열은 뺀다(2파일과 같은 규칙 — 고정 행은 보이므로 넣는다).

        값을 받기로 한 패널은 그 칸에서 가져올 값을 보인다(Diff3TableModel.display_text). 그 칸의 제
        원본 값은 화면 어디에도 없으므로 판정에서 뺀다 — 넣으면 '보이지 않는 글자를 찾는' 오동작이 된다.
        """
        excl = self._excluded_cols
        targets = self._targets
        decided = self._has_decisions()
        hidden, frozen = self.panel_b.table.isRowHidden, self.panel_b.table.frozen_rows()
        for r, row in enumerate(self._matrix):
            if r >= frozen and hidden(r):
                continue
            for c, cell in enumerate(row):
                if c in excl:
                    continue
                lv, bv, rv = cell[1], cell[2], cell[3]
                if decided:
                    key = (r, c)
                    shown = [v for v, role in ((lv, ROLE_LEFT), (bv, ROLE_BASE), (rv, ROLE_RIGHT))
                             if key not in targets[role][0] and key not in targets[role][1]]
                    if len(shown) < 3:           # 받는 패널이 있는 칸 — 주는 쪽 값만 화면에 있다
                        if any(match(v) for v in shown):
                            yield key
                        continue
                if match(lv) or (rv != lv and match(rv)) or (bv != lv and bv != rv and match(bv)):
                    yield (r, c)

    def _find_cells(self, term: str) -> list:
        """검색어에 맞는 칸 목록 — 같은 조건으로 다시 물으면 표를 다시 훑지 않는다(2파일
        DiffView._find_cells 와 같은 이유: Enter 를 누를 때마다 표 전체를 훑으면 큰 표에서 굼뜨다).
        결과를 바꾸는 것은 검색어·옵션·표·필터·제외 열·결정이 걸린 칸이다. 표는 identity 로 대조한다
        (새 비교·시트 전환·키 변경이면 다른 객체)."""
        case, word = self.find_case_btn.isChecked(), self.find_word_btn.isChecked()
        key = (term, case, word, self._diff_only, tuple(sorted(self._excluded_cols)),
               tuple((len(d), hash(frozenset(d)) if d else 0)
                     for pair in self._targets.values() for d in pair))
        hit = self._find_cache
        if hit is not None and hit[0] == key and hit[1] is self._matrix:
            return hit[2]
        cells = list(self._iter_find_matches(make_find_matcher(term, case, word)))
        self._find_cache = (key, self._matrix, cells)
        return cells

    def _goto_find(self, direction: int):
        """direction=+1: 다음 찾기, -1: 이전 찾기. 끝에 닿으면 반대편에서 이어 찾는다."""
        term = self.find_edit.text()
        if not term or not self._matrix:
            return
        cells = self._find_cells(term)
        if not cells:
            self.status.showMessage(f'"{term}"과(와) 일치하는 항목이 없습니다.')
            return
        anchor = self._current_anchor()
        wrapped = ""
        if direction > 0:
            target = next((x for x in cells if x > anchor), None)
            if target is None:
                target = cells[0]
                wrapped = "  | 처음부터 다시 검색함"
        else:
            target = next((x for x in reversed(cells) if x < anchor), None)
            if target is None:
                target = cells[-1]
                wrapped = "  | 끝에서부터 다시 검색함"
        self._land_on(*target)
        idx = cells.index(target) + 1
        self.status.showMessage(f'찾기: "{term}" {idx}/{len(cells)}개 일치{wrapped}')

    # ── 이동 ───────────────────────────────────────────────────────────────
    def _goto_btn(self, btn, direction, conflicts):
        if btn.isEnabled():
            self._goto(direction, conflicts)

    def _nav_tables(self) -> tuple:
        return (self.panel_b.table, self.panel_l.table, self.panel_r.table)

    _BASE_FILE = 1      # 가운데(기준)에 없으면 새 행 · 열
    _FILE_NAMES = tuple(_ROLE_NAME[role] for role in _ROLES)

    def _notes_files(self) -> tuple:
        return self._read_paths(), self._read_stats

    def _on_value_notes(self, found):
        super()._on_value_notes(found)
        if found is not None:
            # 시트를 떠나면 결과가 없어질 수 있어 수를 적어 둔다 — P4V 저장 질문이 쓴다(_left_out_report)
            self._formula_only[self._current_sheet] = value_notes.count(found.cells)[0]

    def _nav_data(self) -> tuple:
        return (self._matrix, self._row_masks, self._conf_masks, self._row_meta, self._col_meta3,
                self._raw)

    def _goto(self, direction: int, conflicts: bool):
        if not self._matrix:
            return
        if conflicts:
            self._goto_stop(self._open_conflicts(), direction, "미해결 충돌", "미해결 충돌",
                            "미해결 충돌이 없습니다.")
        else:
            self._goto_change(direction)

    # ── 병합 준비 ──────────────────────────────────────────────────────────
    def _selected_cells(self) -> set:
        out = set()
        for p in self.panels.values():
            out |= p.table.get_selected_cells()
        n = len(self._matrix)
        return {(r, c) for (r, c) in out if 0 <= r < n and 0 <= c < len(self._matrix[r])}

    # 가운데가 대상일 때의 규칙 — 저장 전 집계가 쓴다. 규칙 본문은 _Persp 에 있다.
    def _decision_of(self, cell):
        return self._staged.get(cell) or self._merged.get(cell)

    def _auto_src(self, r, c):
        return self._persp().auto_src(r, c)

    def _record_undo(self, cells, role: str = ROLE_BASE):
        st, mg = self._targets[role]
        self._undo.append([(role, cell, st.get(cell), mg.get(cell)) for cell in cells])

    def _stage_plan(self, plan: dict, undo: bool = True):
        """{(r, c): 출처} 중 아직 결정이 없고 병합할 수 있는 칸을 **가운데로** 준비.
        (준비한 수, 못 하는 수). 자동 병합 전용 — 대상은 언제나 가운데다."""
        cells = {k: v for k, v in plan.items()
                 if k not in self._staged and k not in self._merged}
        bad = set()
        p = self._persp()
        for k, v in list(cells.items()):
            if p.blocked(v) or p.unmergeable(k, v):
                alt = p.auto_src(*k)         # '양쪽이 같게' 는 다른 쪽에서라도
                if alt is None:
                    bad.add(k)
                    del cells[k]
                else:
                    cells[k] = alt
        if not cells:
            return 0, len(bad)
        if undo:
            self._record_undo(cells)
        for k, d in cells.items():
            self._put(ROLE_BASE, k, d)
        self._notify(cells)
        self._set_buttons_enabled(True)
        return len(cells), len(bad)

    @staticmethod
    def _parse_direction(direction):
        """'출처>대상'(역할 글자) → (대상 역할, 그 대상 기준의 SRC_LEFT|SRC_RIGHT). 틀리면 None.
        SRC_LEFT/SRC_RIGHT 만 주면 가운데로 가져온다는 뜻이다(자동 병합·옛 호출)."""
        if direction in _SRC_IDX:
            return ROLE_BASE, direction
        s, sep, t = str(direction).partition(">")
        if not sep or s not in _ROLE_POS or t not in _ROLE_POS or s == t:
            return None
        return t, src_token(t, s)

    def _target_blocked(self, role: str) -> str:
        """role 파일을 저장 대상으로 쓸 수 없는 이유. 쓸 수 있으면 "". 가운데는 저장할 때 따로 본다."""
        if role == ROLE_BASE:
            return ""
        name = _ROLE_NAME[role]
        if self._result_path:
            return "결과 파일이 지정된 병합에서는 가운데(결과) 파일에만 저장할 수 있습니다."
        paths = self.paths()
        mine = paths[_ROLE_POS[role]]
        if os.path.splitext(mine)[1].lower() not in _WRITABLE:
            return (f"{name} 파일은 비교만 지원하는 형식입니다. 저장은 .xlsx, .xlsm 파일만 지원합니다.\n\n"
                    + mine)
        norm = lambda x: os.path.normcase(os.path.abspath(x))
        same = [_ROLE_NAME[o] for o in _ROLES
                if o != role and paths[_ROLE_POS[o]] and norm(paths[_ROLE_POS[o]]) == norm(mine)]
        if same:
            return (f"{name} 패널과 {'·'.join(same)} 패널에 같은 파일이 열려 있어 "
                    "병합할 수 없습니다.")
        return ""

    def _crossed(self, cell, target: str, source: str) -> bool:
        """한 칸에서 한 파일은 **받는 쪽이거나 주는 쪽 하나만** 한다 — 그 규칙에 걸리는 칸.

        가져오는 값은 언제나 그 파일의 **원본 값**이다. 출처 파일이 이 칸에서 다른 파일 값을 받기로
        했다면 화면의 출처 칸은 받을 값을 보이는데 실제로 넘어가는 것은 원본이라 보이는 것과 쓰는
        것이 달라진다. 대상 파일의 이 칸을 다른 파일로 보내기로 한 경우도 같다. 그런 칸은 준비하지
        않고 알린다 — 먼저 걸린 병합 준비를 풀면 된다."""
        st, mg = self._targets[source]
        if cell in st or cell in mg:
            return True
        for role, (st, mg) in self._targets.items():
            if role == target:
                continue
            d = st.get(cell) or mg.get(cell)
            if d and src_role(role, d) == target:
                return True
        return False

    def _stage_selected(self, direction: str):
        """고른 칸을 병합 준비 — direction 은 '출처>대상'(우클릭 메뉴·단축키가 보낸다)."""
        parsed = self._parse_direction(direction)
        if not self._matrix or parsed is None or self._computing or self._refuse_if_saving():
            return
        target, src = parsed
        why = self._target_blocked(target)
        if why:
            QMessageBox.information(self, "알림", why)
            return
        p = self._persp(target)
        why = p.blocked(src)
        if why:
            QMessageBox.information(self, "알림", why)
            return
        source = src_role(target, src)
        other = SRC_RIGHT if src == SRC_LEFT else SRC_LEFT
        sname, tname, oname = p.name(src), p.name(), p.name(other)
        t_wa = tname + ("와" if target == ROLE_BASE else "과")
        picked = self._selected_cells()
        changed = {k for k in picked if self._matrix[k[0]][k[1]][0] != S3_SAME}
        only = [k for k, note in self._shown_notes.items()
                if note.kind == value_notes.FORMULA and k in picked] if self._formulas_on() else ()
        if not changed:
            QMessageBox.information(self, "알림", _FORMULA_ONLY if only else "선택한 셀 중 변경된 셀이 없습니다.")
            return
        # 걸 칸 · 풀 칸 · 거절할 행을 먼저 모두 정한 뒤 한 번에 적용한다 — 아래의 안내 숫자도 이 계획에서 센다.
        plan = plan_stage(p, src, changed, lambda k: self._crossed(k, target, source),
                          leave_conflicts=bool(self._result_path), settle=bool(self._result_path),
                          key_col=self._matrix_key[0])
        moved = {k for k in plan.put if p.decision_of(k) != src} | plan.release
        held = (f"  | 다른 병합 준비에 사용 중인 셀 {len(plan.crossed)}개 제외됨" if plan.crossed else "")
        if plan.refused:
            held += (f"  | {self._rows_text(plan.refused)} 제외됨"
                     "(다른 병합 준비에 사용 중인 셀 포함)")
        if not moved:
            if plan.put:
                self.status.showMessage(f"선택한 셀은 이미 '{sname} → {tname}' 방향으로 병합 준비되어 있습니다.{held}"
                                        f"  | {self._summary()}")
                return
            if plan.crossed or plan.refused:
                why = (f"선택한 셀은 다른 방향의 병합 준비에 사용 중입니다.\n"
                       + ("추가되거나 삭제된 행은 행 전체를 함께 병합해야 합니다.\n"
                          if plan.refused else "")
                       + "기존 병합 준비를 취소한 후 다시 시도하세요.")
            elif plan.noop and not plan.bad:
                why = f"선택한 셀의 {sname} 값이 {t_wa} 같아 병합할 내용이 없습니다."
            else:
                why = f"선택한 열이 {tname} 파일에 없거나 열 구성이 달라 병합할 수 없습니다."
            QMessageBox.information(self, "알림", why)
            return
        self._record_undo(moved, target)
        for k in plan.release:
            p.staged.pop(k, None)
            p.merged.pop(k, None)
        for k in moved - plan.release:
            self._put(target, k, src)
        self._notify(moved)
        self._silent_clear_selection()
        self._set_buttons_enabled(True)
        ready = {k for k in plan.put if k in p.staged}
        head = []
        if plan.release:
            rows = []
            if plan.kept_rows:
                rows.append(f"행 {len(plan.kept_rows)}개 삭제 취소")
            if plan.dropped_rows:
                rows.append(f"행 {len(plan.dropped_rows)}개 추가 취소")
            whose = oname if oname.endswith("쪽") else f"{oname} 쪽"
            head.append(f"{whose} 병합 준비 {len(plan.release)}개 해제, {tname} 값 유지"
                        + (f"({' · '.join(rows)})" if rows else ""))
        note = held
        extra = ready - changed
        settled = {k for k in extra if p.row_meta[k[0]][1] is not None and p.row_has(k[0], src)}
        if extra - settled:
            note += f"  | 같은 행의 셀 {len(extra - settled)}개 포함됨"
        if settled:
            note += f"  | 값이 같은 충돌 {len(settled)}개 함께 해결됨"
        if len(ready) < len(plan.put):
            note += f"  | 이미 저장된 셀 {len(plan.put) - len(ready)}개"
        if plan.open:
            note += f"  | 추가된 행의 충돌 {len(plan.open)}개는 별도로 선택해야 함"
        if plan.noop:
            note += f"  | 값이 같은 셀 {len(plan.noop)}개 제외됨"
        if only:
            note += f"  | 값이 같고 수식만 다른 셀 {len(only)}개 제외됨"
        if plan.bad:
            note += f"  | 열 구성이 다른 셀 {len(plan.bad)}개 제외됨"
        summary = self._summary()

        def compose():
            put = ([f"{sname} → {tname} 병합 준비: 셀 {len(ready)}개"
                    + self._effects_note(target, dict.fromkeys(ready, src))] if plan.put else [])
            return "  | ".join(put + head) + note + f"  | {summary}"
        self._show_prepared(compose)

    def _rows_text(self, rows) -> str:
        """'행 2개(5, 9)' — 키 값(없으면 화면 행 번호) 세 개까지."""
        kc = self._matrix_key[0]
        names = []
        for r in sorted(rows)[:3]:
            cell = self._matrix[r][kc] if 0 <= kc < len(self._matrix[r]) else ("", "", "", "")
            names.append(next((v for v in (cell[2], cell[1], cell[3]) if v), f"{r + 1}행"))
        more = " …" if len(rows) > 3 else ""
        return f"행 {len(rows)}개({', '.join(names)}{more})"

    def _effects_note(self, role: str, cells: dict) -> str:
        """이 결정들이 받는 파일에서 덮는 것 — 수식이 값으로 · 값이 빈칸으로 · 시트 끝에 붙는 새 행 — 과 수식째 들어갈 칸 수.
        수식 좌표를 아직 읽지 못했으면 수식 수는 뺀다(읽히면 _on_formulas_read 가 안내를 고쳐 쓴다). 배열 수식은
        첫 칸을 앞서 준비했는지에 따라 결과가 달라 이 시트의 결정 전체로 센다."""
        p = self._persp(role)
        flags = self._formulas.get(self._current_sheet) or {}
        perm = TARGET_PERM[role]
        sources = {SRC_LEFT: flags.get(perm[0]), SRC_RIGHT: flags.get(perm[2])}
        on = self._current_sheet in (self._formula_sheets() or ())
        decided = {**p.merged, **p.staged}
        arrays, *theirs = (array_ranges(self._read_path_of(x), self._current_sheet, scan=False) for x in (role, perm[0], perm[2]))
        if on:
            arrays = unlike_arrays(p.row_meta, p.col_meta, decided, layout3(), arrays, dict(zip((SRC_LEFT, SRC_RIGHT), theirs)))
        text = _dot(formulas_text(formula_cells(p.matrix, p.row_meta, p.col_meta, cells, layout3(), sources)
                                  if on else 0),
                    effects_text(merge_effects(p.matrix, p.row_meta, p.col_meta, cells, layout3(),
                                               flags.get(role), sources, on)),
                    array_text(array_effects(
                        p.matrix, p.row_meta, p.col_meta, decided, layout3(), arrays)),
                    tail_rows_text(misplaced_new_rows(p.row_meta, cells, layout3())))
        return f"  | {text}" if text else ""

    def _read_path_of(self, role: str) -> str:
        return dict(zip(_ROLES, self._read_paths()))[role]

    def _show_prepared(self, compose):
        """병합 준비 안내 — 수식 위치를 아직 모르면 뒤에서 읽고, 읽히면 떠 있는 안내를 고쳐 쓴다."""
        self._show_composed(compose)
        self._maybe_load_formulas()

    def _on_formulas_read(self, sheet, flags):
        self._formulas[sheet] = flags
        if sheet == self._current_sheet and self._matrix:
            self._redraw_status()
        role = self._save_waiting
        if role is not None and not self._closing and self._formula_count(role) is not None:
            self._save_waiting = None
            self.status.discard_progress(self._save_owner)
            self._set_buttons_enabled(True)
            self._save(role)

    def _formula_count(self, role: str):
        """role 파일에 저장하면 값으로 바뀌는 수식 수(모든 시트, 저장 완료 창과 같은 수). 수식 위치를 읽지 못한
        시트가 있으면 뒤에서 읽기 시작하고 None. 수식째 들어가는 칸은 세지 않는다."""
        sheets = [s for s in self._sheets_to_write(role) if s[4]]
        for name, *_rest in sheets:
            self._load_formulas(name)
        if any(self._formulas.get(s[0]) is None for s in sheets):
            return None
        perm, n, moving = TARGET_PERM[role], 0, self._formula_sheets() or ()
        for name, matrix, row_meta, col_meta, decisions in sheets:
            flags = self._formulas[name]
            n += merge_effects(matrix, row_meta, col_meta, decisions, layout3(), flags[role],
                               {SRC_LEFT: flags[perm[0]], SRC_RIGHT: flags[perm[2]]}, name in moving).formulas
        return n

    def _maybe_load_formulas(self):
        """칸을 처음 고르거나 병합을 준비하면 세 파일의 수식 칸 좌표를 뒤에서 읽는다(보기만 하는 시트는 읽지 않는다)."""
        if self._matrix and not self._computing:
            self._load_formulas(self._current_sheet)

    def _load_formulas(self, sheet):
        if sheet in self._formulas or not self._template:
            return
        self._formulas[sheet] = None
        reads = dict(zip(_ROLES, self._read_paths()))
        w = Formula3Worker(reads, sheet)
        session = self._session
        connect_read(self, w, lambda: self._session == session,
                     lambda flags: self._on_formulas_read(sheet, flags))
        w.start(QThread.LowestPriority)

    def _unstage_selected(self):
        """고른 칸의 병합 준비·병합을 푼다 — 어느 파일로 보내기로 한 것이든 모두."""
        if self._computing or self._refuse_if_saving():
            return
        sel = self._selected_cells()
        entry, touched, before = [], set(), self.unmerged_unsaved()
        for role in _ROLES:
            st, mg = self._targets[role]
            cells = {k for k in sel if k in st or k in mg}
            if not cells:
                continue
            p = self._persp(role)
            # 지운 행을 가져온 결정은 행 전체로 — 일부만 풀면 반쪽짜리 빈 행이 남는다.
            # 새 행(대상에 없는 행)도 행째로 — 키 칸만 풀면 키 없는 행이 들어간다(검토 실측).
            for src in _SRC_IDX:
                rows = [k for k in cells
                        if p.decision_of(k) == src
                        and not p.row_has(k[0], src) and p.row_meta[k[0]][1] is not None]
                for r in {k[0] for k in rows}:
                    cells |= {(r, c) for c in range(len(p.matrix[r]))
                              if p.decision_of((r, c)) == src}
            for r in {k[0] for k in cells if p.row_meta[k[0]][1] is None}:
                cells |= {(r, c) for c in range(len(p.matrix[r])) if p.decision_of((r, c))}
            entry += [(role, cell, st.get(cell), mg.get(cell)) for cell in cells]
            for k in cells:
                st.pop(k, None)
                mg.pop(k, None)
            touched |= cells
        if not entry:
            QMessageBox.information(self, "알림", "선택한 셀 중 병합 준비 또는 병합된 셀이 없습니다.")
            return
        self._undo.append(entry)
        self._notify(touched)
        self._silent_clear_selection()
        self._set_buttons_enabled(True)
        had_merged = self.unmerged_unsaved() - before
        note = (f"  | 병합 취소된 셀 {had_merged}개는 다음 저장 시 파일에 반영됨"
                if had_merged else "")
        self.status.showMessage(f"병합 준비 취소: 셀 {len(entry)}개{note}  | {self._summary()}")

    def _auto_merge(self):
        if not self._matrix or self._computing or self._refuse_if_saving():
            return
        if self._auto_risk:
            what, todo = _RISK_HELP.get(self._auto_risk, ("행이", _USE_SHARED_KEY))
            QMessageBox.information(
                self, "알림", f"{self._auto_risk}. {what} 잘못 연결될 수 있어 자동 병합을 실행하지 않습니다.\n"
                f"{todo}")
            return
        n, bad = self._stage_plan(auto_merge_plan(self._matrix, self._row_meta, self._ambiguous))
        note = f"  | 병합할 수 없는 셀 {bad}개" if bad else ""
        if not n:
            self.status.showMessage("자동 병합할 변경 내용이 없습니다." + note)
            return
        summary, cells = self._summary(), dict(self._staged)
        self._show_prepared(lambda: f"자동 병합 준비: 셀 {n}개{self._effects_note(ROLE_BASE, cells)}{note}  | {summary}")

    def _undo_last(self):
        if self._computing or self._refuse_if_saving():
            return
        if not self._undo:
            self.status.showMessage("실행 취소할 작업이 없습니다.")
            return
        entry = self._undo.pop()
        for role, cell, staged, merged in entry:
            st, mg = self._targets[role]
            st.pop(cell, None)
            mg.pop(cell, None)
            if staged is not None:
                st[cell] = staged
            if merged is not None:
                mg[cell] = merged
        self._notify([cell for _role, cell, _s, _m in entry])
        self._silent_clear_selection()
        self._set_buttons_enabled(True)
        self.status.showMessage(f"실행 취소: 셀 {len(entry)}개  | {self._summary()}")

    # ── 저장 ───────────────────────────────────────────────────────────────
    def _saving_now(self) -> bool:
        if self._save_in_flight or self._save_waiting is not None:
            return True
        w = self._merge_worker
        if w is None:
            return False
        try:
            return w.isRunning()
        except RuntimeError:
            self._merge_worker = None
            return False

    def _unvisited_changed_sheets(self):
        """P4V 결과 파일 모드에서, 바뀐 곳이 있는데 열어 보지 않은 시트. 아직 모르면 None.
        가운데에 없는 시트는 어차피 병합할 수 없으니 뺀다."""
        if len(self._sheet_names) <= 1:
            return []
        if self._changed_sheets is None:
            return None
        return [n for n in self._sheet_names
                if n in self._changed_sheets and n not in self._visited
                and self._sheet_in.get(n, (True, True, True))[1]]

    def _left_out_report(self) -> list:
        """P4V 결과에 **들어가지 않는 것** — 사람이 읽을 줄 목록. 결과는 가운데 원본에서 다시
        만들므로, 고르지 않은 칸은 모두 가운데 값으로 남는다(충돌뿐 아니라 한쪽만 바꾼 칸, 가운데에
        없는 열처럼 병합할 수 없는 칸도). 예전엔 충돌만 물어서 나머지가 소리 없이 빠졌다(검토 실측)."""
        if self._matrix:
            self._open_conf[self._current_sheet] = self._count_open()
        lines = [f"[{n}] {why}" for n, why in self._sheet_structure_changes()]
        for n, (conf, other, stuck, misplaced, moved, cols) in self._open_conf.items():
            if not self._sheet_in.get(n, (True, True, True))[1]:
                continue                 # 가운데에 없는 시트 — 위의 시트 줄로 알린다
            name = n if n is not None else "시트"
            if conf:
                lines.append(f"[{name}] 미해결 충돌: 셀 {conf}개")
            if other:
                extra = f"(병합할 수 없는 셀 {stuck}개 포함)" if stuck else ""
                lines.append(f"[{name}] 병합하지 않은 변경: 셀 {other}개{extra}")
            if cols:
                # 칸 수만으로는 어느 열이 통째로 빠지는지 알 수 없었다(v237 검수 three_way-02)
                more = f" 외 {len(cols) - 5}개" if len(cols) > 5 else ""
                lines.append(f"[{name}] 가운데 파일에 없는 열: "
                             + ", ".join(f"{c}({who}, 셀 {k}개)" for c, who, k in cols[:5]) + more)
            if misplaced:
                lines.append(f"[{name}] 시트 끝에 추가: 행 {misplaced}개(화면 위치와 다름)")
            if moved:
                lines.append(f"[{name}] 반영되지 않는 행 순서 변경: {moved}개")
        for name in self._sheet_names if self._formulas_on() else ():
            n = self._formula_only.get(name)
            if n:
                lines.append(f"[{name}] 값은 같고 수식만 다른 셀: {n}개")
            elif n is None and value_notes.FORMULA in self._sheet_notes.get(name, ()):
                lines.append(f"[{name}] 값은 같고 수식이 다른 시트")
            elif n is None and name in self._visited and name in (self._changed_sheets or ()):
                lines.append(f"[{name}] 값은 같고 수식만 다른 셀: 확인하지 않음")      # 확인이 끝나기 전에 떠났다
        if self._formulas_on() and self._sheet_notes_worker is not None:
            lines.append("열지 않은 시트의 값은 같고 수식만 다른 셀: 확인하는 중")
        return lines

    def _sheet_structure_changes(self) -> list:
        """세 파일 중 일부에만 있는 시트 — [(시트, 설명)]. 시트를 통째로 더하거나 지우는 병합은
        하지 않으므로, P4V 결과에서는 이 시트들이 소리 없이 빠지거나 남는다(검토 실측)."""
        out = []
        for n in self._sheet_names:
            pl, pb, pr = self._sheet_in.get(n, (True, True, True))
            if (pl, pb, pr) == (True, True, True):
                continue
            if not pb:
                who = "·".join(w for w, here in (("왼쪽", pl), ("오른쪽", pr)) if here)
                out.append((n, f"{who} 파일에서 추가된 시트(결과에 포함되지 않음)"))
            else:
                who = "·".join(w for w, here in (("왼쪽", pl), ("오른쪽", pr)) if not here)
                out.append((n, f"{who} 파일에서 삭제된 시트(결과에 유지됨)"))
        return out

    def _save(self, role: str | None = None, *, allow_ref_breaks: bool = False):
        """role 파일에 걸린 결정을 그 파일에 쓴다. role 을 안 주면(Ctrl+S) 병합 준비가 걸린 파일이
        하나일 때 그 파일 — 여럿이면 아무 쪽도 쓰지 않고 알린다(2파일의 Ctrl+S 와 같은 규칙:
        단축키가 어느 파일을 바꿀지 임의로 고르지 않는다)."""
        if self._saving_now() or not self._compared or self._computing:
            return
        if self._carry is not None:
            return                       # 키를 바꿔 다시 비교하는 중
        if role is None:
            dirty = [x for x in _ROLES if self._savable(x)]
            if len(dirty) > 1:
                what = "저장할 내용이" if any(map(self._mode_changed, dirty)) else "병합 준비가"
                self.status.showMessage(
                    "·".join(_ROLE_NAME[x] for x in dirty)
                    + f" 파일에 {what} 있습니다. 저장할 파일의 [저장]을 클릭하세요.")
                return
            role = dirty[0] if dirty else ROLE_BASE
        if not self._savable(role):
            self.status.showMessage("저장할 변경 내용이 없습니다.")
            return
        why = self._target_blocked(role)
        if why:
            QMessageBox.information(self, "저장할 수 없는 형식", why)
            return
        if self._session_paths and tuple(
                self.panels[r].typed_path() for r in (ROLE_LEFT, ROLE_BASE, ROLE_RIGHT)) != self._session_paths:
            QMessageBox.warning(
                self, "저장 중단",
                "입력한 경로가 현재 비교 중인 파일과 달라 저장을 중단했습니다.\n"
                "경로 입력란에서 Enter 키를 눌러 다시 비교하거나, 이전 경로로 되돌린 후 저장하세요.")
            return
        b = self.paths()[1]
        out = self._out_path_of(role)
        # 바탕 = 그 파일의 원본 사본. 가운데는 _template, 양옆은 세션을 열 때 떠 둔 사본.
        template = self._template if role == ROLE_BASE else self._snap.get(role, "")
        for p in ((b, out) if role == ROLE_BASE else (out,)):
            if os.path.splitext(p)[1].lower() not in _WRITABLE:
                QMessageBox.information(
                    self, "저장할 수 없는 형식",
                    "3파일 병합 결과는 .xlsx, .xlsm 파일에만 저장할 수 있습니다.\n\n" + p)
                return
        if _is_file_locked(out):
            QMessageBox.warning(self, "저장할 수 없음",
                                f"파일을 저장할 수 없습니다.\n{blocked_reason(out)}\n\n{out}")
            self.refresh_read_only()
            return
        if _stat(out) != self._out_stats.get(role):
            save_guard.warn_changed_outside(self, out)
            return
        left_out = None
        if role == ROLE_BASE and self._result_path:
            pending = self._unvisited_changed_sheets()
            if pending is None:
                self.status.showMessage("시트별 변경 내용을 확인하는 중입니다. 잠시 후 다시 저장하세요.")
                return
            if pending:
                QMessageBox.warning(
                    self, "확인하지 않은 시트",
                    "다음 시트에 확인하지 않은 변경 내용이 있습니다. "
                    "시트를 열어 확인하지 않으면 변경 내용이 결과 파일에 포함되지 않습니다.\n"
                    "각 시트를 확인한 후 다시 저장하세요.\n\n" + "\n".join(pending))
                return
            # P4V 는 이 결과를 '해결됨'으로 받는다 — 결과에 들어가지 않는 것을 모두 보여 주고 묻는다.
            left_out = None if allow_ref_breaks else self._left_out_report()
        # 값·서식을 가져올 파일 — 대상을 가운데에 둔 모양의 왼쪽·오른쪽 자리 파일(읽는 사본)
        reads = dict(zip(_ROLES, self._read_paths()))
        perm = TARGET_PERM[role]
        sources = {SRC_LEFT: reads[perm[0]], SRC_RIGHT: reads[perm[2]]}
        # 결과가 없는 수식은 빈 셀로 저장된다 — 쓰기 전에 묻는다(2파일과 같다). 이미 저장한 병합은 다시 묻지 않는다.
        # '수식 포함' 이면 수식째 들어가므로 옮기지 못한 것만 워커가 묻는다(SaveRisks.blank). 그렇게 저장한 뒤 끄면
        # 병합한 칸의 수식도 이번에 빈 셀이 된다.
        formulas = self._formula_sheets()
        uncached = [] if allow_ref_breaks or formulas is not None else save_guard.uncached_sources(
            self._sheets_to_write(role, staged_only=not self._mode_changed(role)), layout3(), sources)
        note = ""
        if left_out or uncached:
            # 어차피 묻는 창에 값으로 바뀌는 수식 수를 함께 적는다. 위치를 아직 읽는 중이면 읽힌 뒤 이어서 저장한다.
            n = self._formula_count(role)
            if n is None:
                self._save_waiting = role
                self._set_buttons_enabled(False)
                self.status.showMessage("저장할 내용을 확인하는 중...", owner=self._save_owner)
                self.status.begin_busy(owner=self._save_owner)
                return
            note = save_guard.formulas_text(n) if n else ""
        if left_out:
            ans = QMessageBox.question(
                self, "포함되지 않는 변경 내용",
                "다음 항목은 결과 파일에 반영되지 않습니다. 해당 항목은 가운데 파일의 내용으로 저장됩니다.\n\n"
                + "\n".join(left_out) + (f"\n\n{note}" if note else "") + "\n\n계속 저장하시겠습니까?",
                QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
            if ans != QMessageBox.Yes:
                self.status.showMessage(
                    "저장이 취소되었습니다.  | 다음 충돌: Alt+Shift+↓  | 다음 변경: Alt+↓")
                return
            note = ""                        # 이미 알렸다
        if not save_guard.confirm_uncached(self, uncached, note):
            return
        self._set_buttons_enabled(False)
        self.status.showMessage("저장 중...", owner=self._save_owner)
        self.status.begin_busy(owner=self._save_owner)
        w = Merge3Worker(template, out, self._sheets_to_write(role), sources,
                         allow_ref_breaks=allow_ref_breaks, with_formulas=formulas,
                         # 앞서 확인하고 저장한 칸은 빈 셀이 되는지 다시 묻지 않는다(모두 새로 쓰므로 워커는 구분하지 못한다)
                         settled=None if self._mode_changed(role) else
                         {name: mg for name, (_st, mg) in self._decided_sheets(role).items()},
                         # 비교할 때의 상태 — 질문 창이 떠 있거나 쓰는 동안 바뀌면 워커가 멈춘다
                         expect={out: self._out_stats.get(role)})
        w.ref_breaks.connect(self._on_ref_breaks)
        self._save_context = (out, self._session, role)
        w.done.connect(self._on_save_done)
        w.error.connect(self._on_save_error)
        w.finished.connect(w.deleteLater)
        self._merge_worker = w
        self._save_in_flight = True
        self._saving_role = role
        w.start()

    @pyqtSlot(int)
    def _on_save_done(self, count):
        self._on_saved(count, *self._save_context)

    @pyqtSlot(object)
    def _on_ref_breaks(self, breaks):
        save_guard.on_three_way_ref_breaks(self, self._saving_role, self._merge_worker, breaks)

    @pyqtSlot(object)
    def _on_save_error(self, msg: str):
        self._save_in_flight = False
        changed = getattr(self._merge_worker, "changed_path", None)
        if changed:
            # 저장하는 동안 외부에서 바뀌었다 — 파일은 쓰지 않았고 준비는 그대로다
            self.status.end_progress(owner=self._save_owner)
            self._set_buttons_enabled(True)
            save_guard.warn_changed_outside(self, changed)
        else:
            self._on_error(msg, saving=True)
        if self._session_after_save and not self._closing:
            self._start_session()

    def _on_saved(self, count: int, out: str, session=None, role: str = ROLE_BASE):
        counts = getattr(self._merge_worker, "counts", None)
        made = _counts_text(counts)
        note = "".join(f"\n{t}" for t in (made, _side_effects_text(counts), formula_result_text(
            getattr(self._merge_worker, "formulas", None))) if t)
        if note:
            note = "\n" + note
        note += save_guard.unmoved_note(self._merge_worker) + save_guard.recalc_note(self._merge_worker)
        self._save_in_flight = False
        if role == ROLE_BASE:
            self._result_saved = True      # 결과 파일을 썼다(P4V 병합 닫기 확인)
        self.status.discard_progress(self._save_owner)
        clear_values_cache()
        if self._closing:
            QMessageBox.information(self, "저장 완료", f"병합 결과를 저장했습니다.\n\n{out}{note}")
            return
        if self._session_after_save:
            # 저장 중에 파일을 바꾸거나 새로고침했다 — 미뤄 둔 다시 열기를 지금 한다
            self._start_session()
            QMessageBox.information(self, "저장 완료", f"병합 결과를 저장했습니다.\n\n{out}{note}")
            return
        if session is not None and session != self._session:
            return                       # 저장 뒤 파일을 새로 열었다 — 지금 화면과 무관
        st, mg = self._targets[role]
        moved = list(st)
        mg.update(st)
        st.clear()
        for s in self._sheet_cache.values():
            cst, cmg = ((s["staged"], s["merged"]) if role == ROLE_BASE
                        else s.get("side", {}).get(role, ({}, {})))
            cmg.update(cst)
            cst.clear()
        self._undo.clear()
        self._saved[role] = {name: dict(m) for name, (_st, m) in self._decided_sheets(role).items()
                             if m}
        self._lost[role] = set()
        # 지금 버튼이 아니라 그 저장이 쓴 상태다
        self._saved_mode[role] = getattr(self._merge_worker, "with_formulas", None) is not None
        if role == ROLE_BASE:
            self._result_synced = True
        # 워커가 파일을 바꾼 직후에 뜬 상태 — 그 뒤에 외부에서 바뀐 것까지 앱이 쓴 것으로 보지 않는다
        self._out_stats[role] = getattr(self._merge_worker, "saved_stat", None) or _stat(out)
        self.refresh_read_only()
        self._notify(moved)
        self._set_buttons_enabled(True)
        msg = f"저장 완료: {os.path.basename(out)}" + (f"  | {made}" if made else "")
        self.status.showMessage(f"{msg}  | {self._summary()}")
        QMessageBox.information(self, "저장 완료", f"병합 결과를 저장했습니다.\n\n{out}{note}")

    def _on_error(self, msg: str, *, saving=False):
        self._computing = False
        if self._pending_sheet_diff and self._sheet_check == "busy":
            self._set_sheet_check("failed")      # 첫 비교가 끝나야 시작하는 판정 — 아직 돌지 않았다
        self.status.end_progress(owner=self._save_owner if saving else self._read_owner)
        if not self._matrix and not saving:
            self._reset_compare_state()
        self._set_buttons_enabled(True)
        line = getattr(msg, "line", "")
        self.status.showMessage(line or f"오류: {msg}")
        QMessageBox.critical(self, "오류", msg if line else f"작업을 완료하지 못했습니다.\n\n{msg}")

    def _set_buttons_enabled(self, enabled: bool):
        has = enabled and bool(self._matrix)
        if not has and self.window().focusWidget() is self.find_edit:
            self.panel_b.table.setFocus()        # 끄면 경로칸으로 옮겨 가 이어 친 글자가 경로를 덮는다(2파일과 같음)
        for b in (self.diff_only_btn, self.prev_diff_btn, self.next_diff_btn,
                  self.find_edit, self.find_case_btn, self.find_word_btn,
                  self.find_prev_btn, self.find_next_btn):
            b.setEnabled(has)
        # 저장에 쓰는 상태라 저장 버튼처럼 빈 시트에서도 켠다 — 저장 · 비교 · 저장 질문을 준비하는 동안은 바꿀 수 없다
        self.formula_btn.setEnabled(enabled and self._compared and self._has_workbooks())
        # 저장 버튼은 그 패널 파일에 저장할 결정이 있을 때만(2파일과 같음). 떠나 둔 시트의 결정도 함께 쓰므로
        # 지금 시트가 비어 있어도 비교만 끝났으면 켠다.
        for role, p in self.panels.items():
            p.save_btn.setEnabled(enabled and self._compared and self._savable(role))
