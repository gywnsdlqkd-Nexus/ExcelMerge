"""파일 비교 뷰 — 파일 쌍 하나의 diff/미리보기/병합/저장을 담당하는 탭 위젯.

구 MainWindow 본문에서 추출됐다. MainWindow는 이제 여러 DiffView/FolderCompareView를
담는 탭 컨테이너 셸이고, 실제 비교 UI·로직은 전부 이 클래스에 있다.

동작은 추출 전과 동일하다. 두 가지만 의도적으로 바뀌었다:
 ① 상태바를 직접 소유하지 않고 MainWindow가 만든 공유 QStatusBar를 주입받는다(self.status).
 ② 단축키 컨텍스트가 ApplicationShortcut → WidgetWithChildrenShortcut 로 바뀌어,
    포커스된(활성) 탭에서만 발화한다(탭 여러 개일 때 중복 발화 방지).
"""
import os
from collections import Counter

from PyQt5.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QSplitter, QMessageBox,
    QShortcut, QAbstractItemView,
)
from PyQt5.QtCore import Qt, pyqtSignal, QThread, pyqtSlot
from PyQt5.QtGui import QIcon, QKeySequence
from .colref import get_column_letter

from .diff_engine import (ContentPairs, column_tags, count_changed_masked, keep_mask, match_columns,
                          match_key, name_text, usable_col_meta, file_keys, join_key, key_cols, one_key,
                          row_change_masks)
from .header_row import auto_key
from .loaders import (
    SAVABLE_EXTS, array_ranges, list_sheet_names, clear_values_cache, delimiter_note, json_section_note,
    text_decode_note, uncached_formulas, with_extra_keys,
)
from .panels import FilePanel
from .prefs import (load_key_prefs, load_last_key, save_last_key, forget_last_key,
                    load_last_key_name, load_last_excluded, save_last_excluded,
                    forget_last_excluded,
                    load_sheet_keys2, save_sheet_key2, save_sheet_keys2, forget_sheet_key2, load_sheet_excluded2,
                    save_sheet_excluded2, has_sheet_memory,
                    load_last_sheet, save_last_sheet, add_path_history)
from .theme import APP_QSS, DIFF_COLORS, ui_font, ext_tab_icon
from . import staging
from .merge_build import expand_whole_rows, opposite_on_one_side_rows, whole_row_unstage
from . import save_guard
from . import confirm
from . import merge_notes
from . import value_notes
from .constants import STATUS_SAME, DIR_A2B, DIR_B2A, ErrorText
from .change_nav import ChangeNav
from .file_replace import file_stat as _file_stat
from .compare_toolbar import DIFF_ONLY_TIP, FORMULA_TIP2, build_find_box, add_legend, make_find_matcher
from .widgets import (
    ExcelTableView, MinimapScrollBar, SheetTabBar, FreezeController,
)
from .worker_delivery import connect_read, finish_workers
from .workers import (
    LoadWorker, PreviewWorker, StagedMergeWorker, FormulaFlagWorker, SheetDiffWorker,
    DiffWorker,
)
from .xlsx_writer import _is_file_locked


class _RowNames:
    """저장한 뒤 다시 비교한 표에서 같은 행을 찾는 이름 — name(r) 로 붙이고, 새 표의 find(이름) 으로 찾는다.

      · 머리글까지의 행 — 위치.
      · 키로 맞춘 행 — 키(여러 열이면 엔진과 같은 묶은 키 글자, join_key). 정확히 같은 키가 먼저고, 없으면
        대소문자만 다른 키를 양쪽 표에 하나뿐일 때만.
      · 내용으로 짝지은 행(by_content — 키가 겹치거나 빔)과 키가 빈 행 — 키로는 다른 행과 구별되지 않는다.
        이번 저장이 **쓰지 않은 파일**(keep: 0 A · 1 B)의 행 번호는 그대로이므로 그 번호로 찾고, 두 파일의
        값이 모두 저장 뒤에 있어야 할 값과 같은지 확인한다. 그 파일에 없는 행은 값이 같은 행이 하나뿐일
        때만. 어긋나면 찾지 않는다 — 준비를 다른 행에 붙이느니 풀고 알린다. 저장으로 겹치던 행이 지워져
        새 표에서는 키로 맞춰졌을 수 있으므로, 찾을 때는 키로 맞춘 행까지 본다.
    키가 없는 행 순서 모드(kcs 가 빔)는 저장으로 행이 지워지거나 붙으면 위치가 밀려 이름이 없다.
    """

    def __init__(self, matrix, row_meta, key_row, key_col, by_content, keep: int):
        self.matrix, self.meta = matrix, row_meta
        self.kr, self.kcs = key_row or 0, key_cols(key_col)
        self.by_content, self.keep = by_content or (), keep
        self._at = None

    def _key(self, r: int) -> str:
        row = self.matrix[r]
        if r in self.by_content or not all(c < len(row) for c in self.kcs):
            return ""
        if len(self.kcs) > 1:
            return join_key([row[c][1] or row[c][2] for c in self.kcs])
        k = row[self.kcs[0]][1] or row[self.kcs[0]][2]
        return "" if isinstance(k, ErrorText) else k      # 오류 칸은 키가 아니다

    def _index(self):
        if self._at is None:
            keys, folds, nums, only = {}, {}, {}, {}
            for r in range(self.kr + 1, len(self.matrix)):
                k = self._key(r)
                if k:
                    keys.setdefault(k, []).append(r)
                    folds.setdefault(match_key(k), []).append(r)
                n = self.meta[r][self.keep] if r < len(self.meta) else None
                if n is None:
                    only.setdefault(self._values(r), []).append(r)
                else:
                    nums[n] = r
            self._at = keys, folds, nums, only
        return self._at

    def _values(self, r: int) -> tuple:
        return tuple((a, b) for _st, a, b in self.matrix[r])

    def name(self, r: int):
        if not self.kcs or not (0 <= r < len(self.matrix)):
            return None
        if r <= self.kr:
            return ("head", r)
        k = self._key(r)
        if k:
            fold = match_key(k)
            return ("key", k, fold if len(self._index()[1][fold]) == 1 else None)
        return ("row", self.meta[r][self.keep] if r < len(self.meta) else None, self._values(r))

    def find(self, name):
        if not name or not self.kcs:
            return None
        if name[0] == "head":
            return name[1] if name[1] <= self.kr and name[1] < len(self.matrix) else None
        keys, folds, nums, only = self._index()
        if name[0] == "key":
            at = keys.get(name[1]) or (folds.get(name[2]) if name[2] is not None else None) or ()
            return at[0] if len(at) == 1 else None
        if name[1] is not None:
            r = nums.get(name[1])
            return r if r is not None and self._values(r) == name[2] else None
        at = only.get(name[2], ())
        return at[0] if len(at) == 1 else None


def _header_ids(head: list) -> list:
    """머리글 글자들 → 열마다의 이름. 같은 이름(빈 머리글도 하나의 이름이다)이 여럿인 열은 (이름, 몇 번째, 모두 몇 개) —
    개수가 달라지면 몇 번째인지로도 같은 열을 가릴 수 없으므로 함께 적어 견준다. 한 파일 안에서 이름은 겹치지 않는다."""
    total = Counter(head)
    return [(n, i, total[n]) if total[n] > 1 else n for n, i in column_tags(head)]


def _plain(name) -> str:
    """열 이름(_header_ids)의 글자."""
    return name if isinstance(name, str) else name[0]


def _col_name(col_meta, c: int) -> tuple:
    """다시 비교한 뒤에도 같은 열을 찾는 이름 — (A 파일의 열, B 파일의 열). 위치 기준이면 둘이 같은 번호다."""
    return tuple(col_meta[c]) if (col_meta and 0 <= c < len(col_meta)) else (c, c)


_NAV_BACK = 200      # 저장으로 지워진 행 앞에서 남은 행을 찾아볼 범위


def _released_note(n: int) -> str:
    return f"  | ⚠ 대상을 찾을 수 없는 병합 준비 {n}개 해제됨" if n else ""


def _without_same(matrix, undo: list) -> list:
    """실행 취소 목록(_undo_stack)에서 값이 같은 셀을 뺀 것 — '수식 포함' 을 끈 뒤 되살아나지 않게."""
    def left(cells):
        return [x for x in cells if matrix[x[0]][x[1]][0] != STATUS_SAME]
    out = []
    for kind, cells, *rest in undo:
        if kind == "stage":
            cells, prev = left(cells), [(rc, d) for rc, d in rest[1] if left([rc])]
            if cells or prev:
                out.append((kind, cells, rest[0], prev))
        else:
            cells = [(rc, d) for rc, d in cells if left([rc])]
            if cells:
                out.append((kind, cells))
    return out


def _formula_head(key_row: int, key_col) -> int:
    """저장 워커에 알릴 머리글 행 — 행 순서로 비교하면 머리글이 따로 없다(compute_diff 도 키 행을 쓰지 않는다)."""
    return key_row if key_cols(key_col) else -1


def _nav_idents(rows: _RowNames, col_meta, pos) -> dict | None:
    """저장한 뒤 이어 갈 자리 — 서 있던 칸의 이름. 그 행이 저장으로 지워지면 바로 앞에 남은 행 다음부터 잇는다."""
    if pos is None:
        return None
    r, c = pos
    return {"pos": pos, "col": _col_name(col_meta, c),
            "rows": [rows.name(k) for k in range(r, max(-1, r - _NAV_BACK), -1)]}


def _find_nav_pos(nav, rows: _RowNames, cols: dict):
    if nav is None:
        return None
    if not rows.kcs:
        return nav["pos"]                # 행 순서로 맞춘 표는 저장해도 자리가 그대로다(한쪽 행은 끝에만 있다)
    for back, name in enumerate(nav["rows"]):
        r = rows.find(name)
        if r is not None:
            return (r, len(cols) if back else cols.get(nav["col"], nav["pos"][1]))
    return None


def _carry_from_snap(name, snap, keep: int, saved: dict) -> dict:
    """저장한 시트(snap — DiffView._snapshot)를 다시 읽은 뒤 되살릴 것. keep: 이번에 쓰지 않은 파일(0 A · 1 B),
    saved: 저장했지만 snap 의 값에는 아직 옮기지 않은 준비. 제외 열도 담는다 — 파일별 기억이 저장 직전의 화면과
    같다는 보장이 없다(키를 바꾸면 화면의 제외는 풀려도 기억은 남는다)."""
    matrix, cm = list(snap["matrix"]), snap["col_meta"]
    kr, kc, _pos = snap["key"]
    # 저장이 끝난 모양으로 — 이름은 저장 뒤에 있어야 할 값으로 붙인다(_RowNames)
    for r in {r for r, _c in saved}:
        matrix[r] = list(matrix[r])
    for (r, c), d in saved.items():
        v = matrix[r][c][1 if d == DIR_A2B else 2]
        matrix[r][c] = (STATUS_SAME, v, v)
    rows = _RowNames(matrix, snap["row_meta"], kr, kc, snap["by_content"], keep)
    merged = {*snap["merged"], *saved}
    staged = {rc: d for rc, d in snap["staged"].items() if rc not in saved}
    names = {r: rows.name(r) for r in {r for r, _c in (*merged, *staged)}}

    def idents(cells):
        return [((names[r], _col_name(cm, c)), cells[r, c]) for r, c in cells if names[r] is not None]
    left = idents(staged)
    # 값이 같은 셀의 준비는 수식을 병합하려는 것이다('수식 포함') — 값이 달라 준비한 셀과 되살리는 조건이 다르다
    formulas = idents({(r, c): d for (r, c), d in staged.items() if matrix[r][c][0] == STATUS_SAME})
    return {
        # 다시 비교한 것이 이 파일 · 시트 · 키가 아니면 버린다 — 확인 없이 걸면 다른 시트의 같은 키 칸에 준비가
        # 붙었다(검토 실측). 키는 화면 번호가 아니라 파일의 열로 견준다(files).
        "ctx": (*(snap["paths"] or ("", "")), name), "key": snap["key"], "files": file_keys(cm, kc),
        "stats": snap["stats"],              # 저장 직후 두 파일의 상태 — 다시 읽은 것과 다르면 이어 가지 않는다(_carry_here)
        "own": snap["own"], "key_auto": snap["key_auto"], "key_lost": snap["key_lost"],
        "remembered": snap["remembered"], "keep": keep,
        "excluded": {_col_name(cm, c) for c in snap["excluded"]},
        "merged": {i for i, _d in idents(dict.fromkeys(merged))},
        "staged": left, "formulas": {i for i, _d in formulas}, "lost": len(staged) - len(left),
        "nav": _nav_idents(rows, cm, snap["nav_pos"]),
        "diff_only": snap["diff_only"],
    }


def _changed_since(was, now) -> bool:
    """두 파일의 상태(_file_stat) 가운데 하나라도 달라졌나 — 모르는 것(None)은 같다고 본다."""
    return any(x is not None and y is not None and x != y for x, y in zip(was or (), now or ()))


def _keep_order(cols: tuple, was) -> list | None:
    """cols 를 앞선 기억의 열(was) 순서로 늘어놓는 차례. 같은 열들이 아니면 None. 두 파일의 기억은 적힌 순서로 짝을 이루므로,
    열 순서가 다른 파일과 비교했다고 순서를 바꿔 적으면 원래 비교로 돌아갔을 때 짝이 어긋난 것으로 보인다."""
    return [cols.index(c) for c in was] if len(was) == len(cols) and set(was) == set(cols) else None


def _key_after_write(row: int, cols: tuple, was: tuple, raw: list, matrix, row_meta, col_meta, saved: dict, side: int) -> tuple:
    """묶은 키(row 행 · side 파일의 cols 열)를 saved 를 그 파일에 쓴 뒤의 머리글로 적은 기억(load_sheet_keys2). was 는 지금 기억의
    열 이름, raw 는 쓰기 전의 그 파일이다. 머리글을 쓰지 않아도 열이 늘면 빈 이름의 개수가 달라진다. 머리글 행을 지우는 저장이면 None — 그 열이 있는 파일로
    돌아올 때를 위해 기억을 그대로 둔다."""
    at = {c: _col_name(col_meta, c)[side] for _r, c in saved}
    head = [name_text(v) for v in raw[row]]
    width = max([*map(len, raw), *(f + 1 for f in at.values() if f is not None)], default=0)
    now = {n: c for c, n in enumerate(_header_ids(head + [""] * (max(map(len, raw)) - len(head))))}
    cols = tuple(cols[i] for i in _keep_order(cols, [now.get(n) for n in was]) or range(len(cols)))
    head += [""] * (width - len(head))
    for r, c in saved:
        if at[c] is not None and row_meta[r][side] == row:
            if row_meta[r][1 - side] is None:
                return None
            head[at[c]] = name_text(matrix[r][c][2 - side])
    ids = _header_ids(head)
    return row, cols, tuple(ids[c] for c in cols)


class DiffView(QWidget, ChangeNav):
    # 패널에 폴더가 드롭/선택됨 → MainWindow가 이 탭을 폴더 비교로 전환 (side, path)
    folder_requested = pyqtSignal(str, str)
    # 저장을 마쳤다(쓴 파일 경로) — MainWindow 가 그 파일이 든 폴더 비교 탭에 알린다
    file_saved = pyqtSignal(str)
    # 새로고침이 경로칸에 적힌 새 경로를 열었을 수 있다 — MainWindow 가 탭 제목을 다시 적는다
    title_changed = pyqtSignal()

    def __init__(self, status_bar, parent=None):
        super().__init__(parent)
        # MainWindow가 준 이 탭의 상태바(TabStatus). _build_ui 이전에 세팅해야
        # 빌드 중 showMessage 호출이 안전하다.
        self.status = status_bar
        self._read_owner = object()
        self._save_owner = object()
        self._closing = False
        self._load_worker:          LoadWorker | None         = None
        self._preview_workers: dict[str, PreviewWorker | None] = {"a": None, "b": None}
        self._staged_merge_worker: StagedMergeWorker | None = None
        self._formula_flag_worker: FormulaFlagWorker | None = None   # 수식 플래그 지연 로딩
        self._sheet_diff_worker: SheetDiffWorker | None = None        # 시트별 변경 여부(탭 색)
        self._sheet_diff_token: int = 0
        self._pending_sheet_diff = None   # 첫 비교/미리보기 표시 후로 미룬 시트 diff (path_a,path_b,names)
        self._diff_worker: DiffWorker | None = None   # compute_diff 백그라운드
        self._diff_token: int = 0                     # 낡은 diff 결과 폐기용
        self._shown_token: int = 0                    # 화면의 표를 만든 비교 — 다르면 새 비교를 기다리는 중
        self._formula_flags_requested: bool = False   # 이번 비교/미리보기에서 로드 시작 여부
        # 수식 셀 좌표 {(row0,col0)}. None = 아직 안 읽음 — '수식 없음'(빈 집합)과 구분한다.
        self._formula_flags: dict = {"a": None, "b": None}
        self._saving_notes: str = ""   # 이번 저장이 덮는 수식·빈칸·끝에 붙는 새 행(저장 완료 창)
        self._read_only: dict = {"a": False, "b": False}   # 마지막으로 본 쓰기 속성
        self._saving_side: str = "a"
        self._diff_matrix: list[list] = []
        # 행별 '변경된 열' 비트마스크 — _diff_matrix 의 파생 상태(diff_engine.row_change_masks).
        # 필터/미니맵/변경점 이동/변경 셀 수가 공유한다. DiffWorker 가 만들어 보내고,
        # 이후 매트릭스를 바꾸는 곳은 _set_matrix_cell() 하나뿐이다 — 그 밖에서
        # _diff_matrix 를 건드리면 마스크와 갈라진다.
        self._row_masks: list = []
        self._diff_row_meta: list = []   # [(orig_a_row, orig_b_row), ...]
        self._by_content: set = set()    # 키가 겹치거나 비어 내용으로 짝지은 화면 행
        self._dropped = 0                # 키가 겹치거나 빈 행 수(상태바 안내)
        # 병합 완료(저장 확정) 셀. _staged 와 똑같이 populate 에서 두 모델에 **참조로**
        # 넘어가므로(set_diff_data) 리셋은 항상 .clear() — 새 객체로 갈아치우면 다음
        # populate 까지 뷰와 모델이 서로 다른 set 을 본다.
        self._merged_cells: set = set()
        # {(r, c): 'a_to_b' | 'b_to_a'}
        # 이 dict 는 populate 에서 두 모델에 **참조로** 넘어간다(set_diff_data).
        # 따라서 리셋은 항상 .clear() 로 — 새 객체로 갈아치우면 다음 populate 까지
        # 모델이 옛 dict 를 들고 있어 뷰와 갈라진다(_recompute_diff 는 비동기
        # 워커를 띄우므로 그 창이 실제로 열리고, 찾기와 표시 텍스트가 서로 다른
        # staged 를 보게 된다).
        self._staged: dict = {}
        self._preview_data: dict = {"a": [], "b": []}   # 미리보기 raw data
        self._diff_only: bool = False
        # 찾기 결과 캐시 — (열쇠, 매트릭스 ref, 셀 목록). _find_cells 참고.
        self._find_cache = None
        # 병합 준비/취소 되돌리기(Ctrl+Z).
        #   ("stage",   [cell, ...], direction, [(cell, 예전 방향), ...])
        #   ("unstage", [(cell, direction), ...])
        # ★ 항목은 **현재 매트릭스의 좌표**를 가리킨다. 새 비교/키 변경으로 매트릭스가
        #   재계산되면 같은 (r, c) 가 다른 셀을 뜻하므로 그 경로들에서 반드시 함께 비운다
        #   (그러지 않으면 사용자가 건드린 적 없는 셀의 준비가 조용히 풀린다).
        self._undo_stack: list = []
        # 저장 뒤 다시 비교할 때 되살릴 것(_post_save_carry 참고). None 이면 평소 비교.
        self._post_save_carry = None
        self._raw_data: dict = {"a": [], "b": []}   # 키 열/행 변경 시 재계산용 캐시
        # 키 헤더 앵커 = (키 행, 키 열들). 전역 저장값을 기본으로 로드(없으면 A1 = 0,0).
        # _key_cols 는 화면 열 번호(오름차순), 행 순서로 비교하면 (). 엔진 · 워커에는 one_key() 모양으로 넘긴다.
        self._key_row, kc = load_key_prefs()
        self._key_cols = key_cols(kc)
        self._key_pos = False                   # 자리로 고른 키 — 열 이름 짝이 있어도 위치 기준으로 비교한다
        self._key_lost: tuple = ()              # 기억한 키 열 가운데 이 파일에서 찾지 못한 열(상태바 안내)
        self._excluded_cols: set[int] = set()   # 변경 검사에서 제외할 (display) 열 인덱스
        # 화면 열 ↔ 파일 열 [(a_col, b_col)]. None/빈 값이면 위치 기준(화면 열 = 파일 열).
        self._diff_col_meta: list | None = None
        # match_columns 의 원본 결과 — 키와 무관하다. 여기서 한 번만 계산해 화면·워커가
        # **같은 것**을 쓰게 한다(따로 계산하면 서로 어긋날 수 있다).
        self._raw_col_match: list | None = None
        self._key_pairs: list | None = None     # 기억한 묶은 키를 찾은 열 짝(_find_key_cols) — 화면도 이 짝으로 맞춘다
        self._sheet_names: list[str] = []       # 현재 시트 탭에 표시 중인 이름 목록(A∪B)
        self._current_sheet: str | None = None  # 현재 비교/미리보기 중인 시트 이름
        # 옛 파일 단위 기억(키·제외)을 이어 쓸 시트 — 파일 경로 → 그 파일을 처음 열 때 뜨는 시트.
        # 처음 본 순간에 정해 둔다(시트를 옮기면 마지막 시트 기억이 바뀌어 기억이 따라 번진다).
        self._legacy_targets: dict = {}
        self._key_mem_name = ""                 # 이 시트 키 기억의 헤더 이름(_apply_remembered_key)
        # 지금 키 행은 제목 줄 아래에서 저절로 찾은 것인가(_apply_auto_key) — 기억하지 않고 읽을 때마다 다시 찾는다.
        self._key_auto = False
        self._key_remembered = False            # 지금 키는 기억에서 찾은 것인가 — 머리글을 저절로 찾지 않는다
        self._key_ctx = None                    # 지금 키를 정한 (파일들, 시트)
        self._key_chosen = None                 # 사용자가 키를 고른 (파일들, 시트) — 기억을 못 남겨도 그 선택이 먼저다
        # 병합 준비가 있는 시트를 떠날 때 그 상태 그대로(3파일 _sheet_cache 와 같다). 예전엔 시트를
        # 옮기면 준비가 조용히 사라졌다(검수 sheets-01). 저장은 이 시트들의 준비도 함께 쓴다.
        self._sheet_cache: dict = {}
        # 저장으로 파일이 바뀐 시트 — 다시 열 때 파일을 다시 읽고 병합 표시·남은 준비를 키·열로
        # 다시 찾는다(_post_save_carry 와 같은 모양).
        self._sheet_carry: dict = {}
        self._saving_jobs: list = []            # 이번 저장이 함께 쓰는 다른 시트 [(이름, snap, 준비)]
        self._compared_paths = self._compared_stats = None      # 비교한 두 파일과 읽을 때의 상태 — _on_loaded
        self._init_nav()

        self._build_ui()
        for _panel in (self.panel_a, self.panel_b):
            _panel.load_guard = self._confirm_new_files
            _panel.table.multi_key = True
        # 로드한 앵커를 두 패널에 반영(헤더 아이콘/하이라이트). 실제 매칭은 로드 후 compute_diff.
        self._show_key()
        self._apply_style()
        # 단축키 — 활성 탭(포커스가 이 뷰나 그 자식에 있을 때)에서만 발화하도록
        # WidgetWithChildrenShortcut 컨텍스트로 스코프. 탭이 여러 개여도 중복되지 않는다.
        undo_sc = QShortcut(QKeySequence("Ctrl+Z"), self)
        undo_sc.setContext(Qt.WidgetWithChildrenShortcut)
        undo_sc.activated.connect(self._undo)
        diff_only_sc = QShortcut(QKeySequence("Ctrl+D"), self)
        diff_only_sc.setContext(Qt.WidgetWithChildrenShortcut)
        diff_only_sc.activated.connect(self._toggle_diff_only_shortcut)
        # F5 — 새로고침 (refresh_btn이 enabled 일 때만 실행)
        refresh_sc = QShortcut(QKeySequence("F5"), self)
        refresh_sc.setContext(Qt.WidgetWithChildrenShortcut)
        refresh_sc.activated.connect(self._on_refresh_shortcut)
        # Alt+↑ / Alt+↓ — 이전/다음 변경 셀로 이동
        prev_diff_sc = QShortcut(QKeySequence("Alt+Up"), self)
        prev_diff_sc.setContext(Qt.WidgetWithChildrenShortcut)
        prev_diff_sc.activated.connect(self._on_prev_diff_shortcut)
        next_diff_sc = QShortcut(QKeySequence("Alt+Down"), self)
        next_diff_sc.setContext(Qt.WidgetWithChildrenShortcut)
        next_diff_sc.activated.connect(self._on_next_diff_shortcut)
        # Alt+PgDn / Alt+PgUp — 다음/이전 변경 시트(탭 전환은 Ctrl+PgDn/PgUp — MainWindow)
        for seq, step in (("Alt+PgDown", +1), ("Alt+PgUp", -1)):
            sheet_sc = QShortcut(QKeySequence(seq), self)
            sheet_sc.setContext(Qt.WidgetWithChildrenShortcut)
            sheet_sc.activated.connect(lambda s=step: self._goto_changed_sheet(s))
        # Ctrl+F — 찾기 입력란으로 포커스 이동
        find_sc = QShortcut(QKeySequence("Ctrl+F"), self)
        find_sc.setContext(Qt.WidgetWithChildrenShortcut)
        find_sc.activated.connect(self._focus_find)
        # Ctrl+S — 병합 준비된 쪽을 저장(패널의 "저장" 버튼과 같은 동작)
        save_sc = QShortcut(QKeySequence("Ctrl+S"), self)
        save_sc.setContext(Qt.WidgetWithChildrenShortcut)
        save_sc.activated.connect(self._on_save_shortcut)

    def _build_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(8, 8, 8, 8)
        root.setSpacing(6)

        # ── 툴바 ──
        toolbar = QHBoxLayout()

        self.diff_only_btn = QPushButton("변경점만 보기")
        self.diff_only_btn.setFixedHeight(36)
        self.diff_only_btn.setFont(ui_font(10))
        self.diff_only_btn.setCheckable(True)
        self.diff_only_btn.setObjectName("toggle_btn")
        self.diff_only_btn.setEnabled(False)
        self.diff_only_btn.setToolTip(DIFF_ONLY_TIP)
        # 툴바 버튼은 키보드 포커스를 가져가지 않는다 — 한 번 누르면 포커스가 버튼에
        # 눌러앉아 PageUp/PageDown·방향키가 표에 닿지 않는다(보고된 버그). 같은 동작이
        # 단축키(Ctrl+D·F5·Alt+↑↓)로도 있으므로 Tab 도달성을 잃어도 손해가 없다.
        self.diff_only_btn.setFocusPolicy(Qt.NoFocus)
        self.diff_only_btn.toggled.connect(self._on_diff_only_toggled)
        toolbar.addWidget(self.diff_only_btn)

        self.formula_btn = QPushButton("수식 포함")
        self.formula_btn.setFixedHeight(36)
        self.formula_btn.setFont(ui_font(10))
        self.formula_btn.setCheckable(True)
        self.formula_btn.setObjectName("toggle_btn")
        self.formula_btn.setEnabled(False)
        self.formula_btn.setToolTip(FORMULA_TIP2)
        self.formula_btn.setFocusPolicy(Qt.NoFocus)
        self.formula_btn.toggled.connect(self._on_formula_toggled)
        toolbar.addWidget(self.formula_btn)

        self.refresh_btn = QPushButton("새로고침")
        self.refresh_btn.setFixedHeight(36)
        self.refresh_btn.setFont(ui_font(10))
        self.refresh_btn.setToolTip("파일을 다시 불러와 비교합니다 (F5)")
        self.refresh_btn.setEnabled(False)
        self.refresh_btn.setFocusPolicy(Qt.NoFocus)
        self.refresh_btn.clicked.connect(self._run_refresh)
        toolbar.addWidget(self.refresh_btn)

        # 이전/다음 변경 셀 이동 버튼
        self.prev_diff_btn = QPushButton("◀ 이전 변경")
        self.prev_diff_btn.setFixedHeight(36)
        self.prev_diff_btn.setFont(ui_font(10))
        self.prev_diff_btn.setEnabled(False)
        self.prev_diff_btn.setToolTip("이전 변경 셀로 이동 (Alt+↑)")
        self.prev_diff_btn.setFocusPolicy(Qt.NoFocus)
        self.prev_diff_btn.clicked.connect(lambda: self._goto_changed(-1))
        toolbar.addWidget(self.prev_diff_btn)

        self.next_diff_btn = QPushButton("다음 변경 ▶")
        self.next_diff_btn.setFixedHeight(36)
        self.next_diff_btn.setFont(ui_font(10))
        self.next_diff_btn.setEnabled(False)
        self.next_diff_btn.setToolTip("다음 변경 셀로 이동 (Alt+↓)")
        self.next_diff_btn.setFocusPolicy(Qt.NoFocus)
        self.next_diff_btn.clicked.connect(lambda: self._goto_changed(+1))
        toolbar.addWidget(self.next_diff_btn)

        # 찾기 — 검색란 + 옵션 토글 + 이전/다음 찾기 버튼 (공용 구성)
        toolbar.addSpacing(16)
        toolbar.addLayout(build_find_box(
            self, "찾을 내용 (Ctrl+F)", self._goto_find,
            "셀 값 검색 (다음: Enter, 이전: Shift+Enter)",
            with_word=True), 1)

        toolbar.addStretch()

        # 범례 (공용)
        add_legend(toolbar, [(lbl, DIFF_COLORS[key]) for lbl, key in (
            ("신규/삭제", "added"), ("변경", "modified"), ("값 외 차이", "noted"),
            ("준비", "staged"), ("병합", "merged"))])

        root.addLayout(toolbar)

        # ── 좌우 패널 ──
        splitter = QSplitter(Qt.Horizontal)
        self.panel_a = FilePanel("A 파일 (원본)", "a")
        self.panel_b = FilePanel("B 파일 (비교)", "b")
        self.panels = {"a": self.panel_a, "b": self.panel_b}   # side 셀렉터 공용 맵
        splitter.addWidget(self.panel_a)
        splitter.addWidget(self.panel_b)
        splitter.setSizes([700, 700])
        root.addWidget(splitter, 1)

        # ── 하단 시트 탭 (엑셀식) — A/B 공통, 시트 이름 기준 비교 ──
        self.sheet_tabs = SheetTabBar()
        self.sheet_tabs.setObjectName("sheet_tabs")
        self.sheet_tabs.setExpanding(False)
        self.sheet_tabs.setDrawBase(True)
        self.sheet_tabs.setElideMode(Qt.ElideNone)   # 이름 축약 금지 — 폭은 텍스트에 맞춰 자동
        self.sheet_tabs.setUsesScrollButtons(True)
        self.sheet_tabs.setFont(ui_font(9))
        self.sheet_tabs.currentChanged.connect(self._on_sheet_tab_changed)
        self.sheet_tabs.hide()   # 시트가 2개 이상일 때만 표시
        root.addWidget(self.sheet_tabs)

        # ── 변경 셀 위치 미니맵: 양쪽 테이블의 세로/가로 스크롤바를 커스텀으로 교체 ──
        # 스크롤 동기화 시그널 연결 전에 교체해야 verticalScrollBar()/horizontalScrollBar()
        # 핸들이 새 객체를 가리킨다.
        for tbl in (self.panel_a.table, self.panel_b.table):
            tbl.setVerticalScrollBar(MinimapScrollBar(Qt.Vertical, tbl))
            tbl.setHorizontalScrollBar(MinimapScrollBar(Qt.Horizontal, tbl))

        # ── 틀 고정: 각 패널 데이터 뷰포트 위에 키 행/열 오버레이 (스크롤바 교체 직후 생성) ──
        self._freeze = {
            "a": FreezeController(self.panel_a.table),
            "b": FreezeController(self.panel_b.table),
        }
        for _fc in self._freeze.values():
            _fc.peers = tuple(self._freeze.values())   # 고정 열 수를 표끼리 같게 정한다

        # ── 상태바 — 초기 안내 ──
        self.status.showMessage(
            "파일을 선택하면 자동으로 비교합니다.  "
            "| 셀 선택 후 우클릭 → 병합 준비 → 저장"
        )

        self._syncing_selection = False
        self._syncing_scroll = False

        # A↔B 대칭 배선 — 스크롤/크기/선택 동기화 (src → dst 양방향 루프)
        # ※ 람다의 루프 변수는 기본값 인자(s=..., d=...)로 바인딩해야 한다.
        for src, dst in ((self.panel_a, self.panel_b), (self.panel_b, self.panel_a)):
            # 스크롤 미러는 반드시 재진입 가드를 거친다 — 가드 없이 valueChanged→setValue를
            # 직접 연결하면 ScrollPerItem(틀고정) + A/B 열폭 차이로 스크롤바 최댓값이 달라
            # 하단/우단에서 clamp 값이 진동하며 동기 재진입 무한루프(UI 먹통)가 난다.
            src.table.horizontalScrollBar().valueChanged.connect(
                lambda v, s=src.table, d=dst.table: self._mirror_scroll(s, d, "h", v))
            src.table.verticalScrollBar().valueChanged.connect(
                lambda v, s=src.table, d=dst.table: self._mirror_scroll(s, d, "v", v))
            # 열/행 크기 동기화 — 사용자 조작에 의한 변경만 (apply_*는 시그널 미발행)
            src.table.column_resized.connect(dst.table.apply_column_width)
            src.table.row_resized.connect(dst.table.apply_row_height)
            # 선택 셀 동기화 — QTableView는 itemSelectionChanged가 없으므로
            # selectionModel().selectionChanged 사용 (selectionModel은 ctor에서 1회 생성)
            src.table.selectionModel().selectionChanged.connect(
                lambda *_, s=src.table, d=dst.table: self._sync_selection(s, d))
            # 드래그 중에는 매 스텝 미러하지 않고 종료 시 1회만 미러한다 — 대량 선택 미러가
            # 드래그 지연의 지배적 원인이었다(측정: 미러 지연만으로 7.6x).
            src.table.drag_selection_finished.connect(
                lambda s=src.table, d=dst.table: self._sync_selection(s, d))
            # 셀값란 높이 스플리터 동기화 (A↔B 대칭)
            src.v_split.splitterMoved.connect(
                lambda _pos, _i, s=src, d=dst: self._sync_splitter(s, d))

        # side별 패널 시그널 배선
        for side, panel in self.panels.items():
            panel.table.stage_requested.connect(self._stage_selected)
            panel.table.unstage_requested.connect(self._unstage_selected)
            panel.table.stage_ignored.connect(self._explain_ignored)
            # 어느 표에서 골랐는지도 넘긴다 — 열을 위치로 견주는 화면에서는 그 파일의 열이라는 뜻이다
            panel.table.key_col_changed.connect(lambda c, s=side: self._on_key_col_changed(c, s))
            panel.table.key_cols_changed.connect(lambda cs, s=side: self._on_key_cols_changed(cs, s))
            panel.table.key_row_changed.connect(self._on_key_row_changed)
            panel.table.columns_exclude_set.connect(self._on_columns_exclude_set)
            panel.save_btn.clicked.connect(
                lambda _=False, s=side: self._save_staged(s))
            panel.file_loaded.connect(
                lambda p, s=side: self._on_file_loaded(s, p))
            panel.path_restored.connect(self.title_changed)
            panel.folder_loaded.connect(
                lambda p, s=side: self.folder_requested.emit(s, p))
            panel.status_message.connect(self.status.showMessage)
            # 첫 셀 선택 시 수식 플래그 지연 로드(파랑 폰트 표시용) 트리거.
            panel.table.selectionModel().selectionChanged.connect(
                lambda *_: self._maybe_load_formula_flags())

    def _apply_style(self):
        self.setStyleSheet(APP_QSS)

    def shutdown(self):
        finish_workers(self, self._staged_merge_worker)

    # ── MainWindow 진입점 ──────────────────────────────────────────────────────

    def load_pair(self, path_a: str = "", path_b: str = "", record: bool = True):
        """MainWindow가 이 뷰에 파일 쌍을 로드한다(경로 세팅 + 비교/미리보기).
        _on_file_loaded 와 동일한 판단 로직을 한곳에 모은 공개 진입점.

        record=False 면 경로칸 히스토리에 남기지 않는다 — 폴더 비교 안에서 파일을 열 때.
        그걸 남기면 폴더를 훑으며 연 파일들이 사용자가 직접 연 파일을 밀어낸다."""
        self._drop_sheet_state()
        if path_a:
            self.panel_a.set_path(path_a)
            if record and os.path.isfile(path_a):
                add_path_history("a", path_a)
        if path_b:
            self.panel_b.set_path(path_b)
            if record and os.path.isfile(path_b):
                add_path_history("b", path_b)
        pa = self.panel_a.get_path()
        pb = self.panel_b.get_path()
        self.refresh_btn.setEnabled(bool(pa) or bool(pb))
        # 시트 탭을 먼저 재구성해 self._current_sheet를 확정한 뒤 비교/미리보기 실행.
        self._rebuild_sheet_tabs()
        if pa and pb:
            self._run_compare()
        elif pa:
            self._run_preview("a", pa)
        elif pb:
            self._run_preview("b", pb)

    def tab_title(self) -> str:
        """탭 라벨용 이름 — 파일명(형식 아이콘은 tab_icon으로 별도 표시). 둘 다 없으면 '새 비교'."""
        for side in ("a", "b"):
            p = self.panels[side].get_path()
            if p:
                return os.path.basename(p)
        return "새 비교"

    def tab_paths(self) -> list:
        """탭 툴팁에 적을 [(이름, 경로)]."""
        return [("A", self.panel_a.get_path()), ("B", self.panel_b.get_path())]

    def tab_icon(self):
        """탭 라벨용 파일 형식 PNG 아이콘. 로드된 파일이 없으면 null QIcon."""
        for side in ("a", "b"):
            p = self.panels[side].get_path()
            if p:
                return ext_tab_icon(os.path.splitext(p)[1].lower())
        return QIcon()

    # ── 파일 미리보기 (비교 전 단독 표시) ────────────────────────────────────────

    def _reset_compare_state(self):
        """비교 결과를 초기화하고 버튼 상태를 되돌린다. 표와 원본도 비운다 — 남기면 새 경로 아래에 앞 파일이 보이고,
        키를 바꾸면 그 원본으로 다시 비교했다."""
        self._raw_data = {"a": [], "b": []}
        self._compared_paths = self._compared_stats = None
        self._drop_value_notes()
        self._diff_matrix = []
        self._row_masks = []
        self._diff_row_meta = []
        self._diff_col_meta = None
        self._nav_pos = None
        self._merged_cells.clear()   # 제자리 비우기 — 선언부 주석 참조
        self._staged.clear()         # 〃
        self._undo_stack.clear()     # 매트릭스가 사라지면 좌표가 무의미
        self._preview_data = {"a": [], "b": []}
        self._clear_row_filter()   # diff 모드의 숨김 행이 미리보기에 남지 않도록 해제
        self._clear_freeze()       # 틀 고정 오버레이도 숨김(미리보기/빈 상태)
        self._excluded_cols.clear()
        self.panel_a.table.set_excluded_cols(self._excluded_cols)
        self.panel_b.table.set_excluded_cols(self._excluded_cols)
        for p in (self.panel_a, self.panel_b):
            p._row_meta = []
            p._staged_display = {}
            p.preview([])
        self.diff_only_btn.setChecked(False)
        self.diff_only_btn.setEnabled(False)
        self.formula_btn.setEnabled(False)
        self.prev_diff_btn.setEnabled(False)
        self.next_diff_btn.setEnabled(False)
        self._set_find_enabled(False)
        self._update_minimap()
        self._set_save_btn_state()

    # ── 시트 탭 ────────────────────────────────────────────────────────────────

    def _rebuild_sheet_tabs(self):
        """A/B 파일의 시트 목록(합집합, A 순서 우선)으로 하단 탭을 재구성한다.
        기존 선택 시트가 새 목록에 있으면 유지, 없으면 첫 시트로. 시트가 1개 이하면 숨김.
        currentChanged 재귀 트리거를 막기 위해 시그널을 차단하고 조작한다."""
        path_a = self.panel_a.get_path()
        path_b = self.panel_b.get_path()
        a_names = list_sheet_names(path_a) if path_a else []
        b_names = list_sheet_names(path_b) if path_b else []

        names: list[str] = list(a_names)
        for n in b_names:
            if n not in names:
                names.append(n)

        # 유지할 인덱스 결정 — 기존 선택 시트가 남아 있으면 그 위치, 아니면 스마트 기본값
        if self._current_sheet in names:
            idx = names.index(self._current_sheet)
        else:
            idx = self._default_sheet_index(names, path_a, path_b)

        self._sheet_names = names
        self._current_sheet = names[idx] if names else None
        for p in (path_a, path_b):
            if p and os.path.abspath(p) not in self._legacy_targets:
                self._legacy_targets[os.path.abspath(p)] = self._legacy_target_sheet(names)

        blocked = self.sheet_tabs.blockSignals(True)
        try:
            while self.sheet_tabs.count() > 0:
                self.sheet_tabs.removeTab(0)
            for n in names:
                self.sheet_tabs.addTab(n)
            if names:
                self.sheet_tabs.setCurrentIndex(idx)
        finally:
            self.sheet_tabs.blockSignals(blocked)

        self.sheet_tabs.setVisible(len(names) > 1)
        # 시트 탭 색칠(변경=노랑)은 모든 시트를 다시 로드하고 큰 값 비교를 하므로 GIL을 오래
        # 잡는다. 첫 비교/미리보기 로드와 동시에 돌리면 그 로드를 2배 가까이 늦춘다(실측).
        # → 색칠은 첫 결과가 화면에 뜬 뒤로 미룬다(_flush_sheet_diff). 색은 부가 정보라 무해.
        self.sheet_tabs.clear_changed()
        self._drop_sheet_notes()
        self._sheet_counts.clear()
        self._sheet_diff_token += 1      # 돌고 있던 판정은 옛 시트 목록 것이다
        self._set_sheet_check("busy" if path_a and path_b and len(names) > 1 else "")
        self._pending_sheet_diff = (path_a, path_b, names)

    def _flush_sheet_diff(self):
        """미뤄둔 시트 diff(탭 색칠)를 시작한다 — 첫 비교/미리보기가 표시된 뒤 호출."""
        pend = self._pending_sheet_diff
        self._pending_sheet_diff = None
        if pend:
            self._start_sheet_diff(*pend)

    def _default_sheet_index(self, names, path_a, path_b) -> int:
        """새 파일을 열 때 기본 시트 인덱스를 고른다.
        1) 파일별 마지막 선택 시트(A 우선, 없으면 B) — 사용자가 고른 적 있으면 그대로.
        2) '!'로 시작하지 않는 첫 시트 — !Define 등 메타/설정 시트를 건너뛰고 데이터 시트로.
        3) 폴백 0.
        열자마자 데이터 시트가 뜨므로 '작은 시트 로드→데이터 시트 재로드' 왕복을 없앤다."""
        if not names:
            return 0
        for p in (path_a, path_b):
            remembered = load_last_sheet(p) if p else None
            if remembered in names:
                return names.index(remembered)
        for i, n in enumerate(names):
            if not n.startswith("!"):
                return i
        return 0

    @staticmethod
    def _legacy_target_sheet(names):
        """옛 파일 단위 기억을 이어 쓸 시트 — '!' 로 시작하지 않는 첫 시트(없으면 첫 시트).

        '마지막으로 본 시트'(last_sheets)로 하면 안 된다. 원래 사고 순서가 'Item 에서 ItemID 키를 잡고
        Reward 로 옮김' 이라, 옛 기억(ItemID)이 그 열을 외래 키로 가진 Reward 에 영구히 붙었다(검수 보완 F7)."""
        if not names:
            return None
        return next((n for n in names if not n.startswith("!")), names[0])

    def _start_sheet_diff(self, path_a, path_b, names):
        """시트 탭이 여럿이고 A/B 두 파일이 모두 있으면, 각 시트의 변경 여부를
        백그라운드로 판정해 변경 탭을 노랑으로 칠한다(값 매트릭스 비교 — 키 무관)."""
        self.sheet_tabs.clear_changed()
        if not (path_a and path_b) or len(names) <= 1:
            return
        self._sheet_diff_token += 1
        token = self._sheet_diff_token
        ctx = (path_a, path_b)
        w = SheetDiffWorker(path_a, path_b, names)
        names = list(names)
        connect_read(self, w, lambda: self._sheet_diff_token == token,
                     lambda changed: self._on_sheet_diff_done(changed, token, ctx, names),
                     error=lambda _msg: self._set_sheet_check("failed"))
        self._sheet_diff_worker = w
        self._set_sheet_check("busy")
        w.start(QThread.LowestPriority)

    def _on_sheet_diff_done(self, changed_names, token, ctx, names):
        # 낡은 결과(파일 바뀜/새 스캔) 무시.
        if token != self._sheet_diff_token:
            return
        if ctx != (self.panel_a.get_path(), self.panel_b.get_path()):
            self._set_sheet_check("failed")
            return
        idx = [i for i, n in enumerate(names) if n in changed_names]
        self.sheet_tabs.set_changed_indices(idx)
        self._set_sheet_check("done")
        self._start_sheet_notes(changed_names)

    def _on_sheet_tab_changed(self, index: int):
        """시트 탭 클릭 — 선택 시트로 비교/미리보기를 재실행한다."""
        if index < 0 or index >= len(self._sheet_names):
            return
        if self._saving_now():
            # 저장이 끝나면 저장한 칸을 '병합됨'으로 옮기는데, 그 좌표는 저장을 시작한 시트의
            # 것이다 — 그 사이 시트를 옮기면 다른 시트에 병합 표시가 붙었다(검토 실측).
            blocked = self.sheet_tabs.blockSignals(True)
            try:
                if self._current_sheet in self._sheet_names:
                    self.sheet_tabs.setCurrentIndex(self._sheet_names.index(self._current_sheet))
            finally:
                self.sheet_tabs.blockSignals(blocked)
            self.status.showMessage("저장 중입니다. 완료된 후 시트를 전환하세요.")
            return
        name = self._sheet_names[index]
        if name != self._current_sheet:
            self._stash_sheet()
            if not self._count_holds():
                self._drop_sheet_count(self._current_sheet)
        self._current_sheet = name
        path_a = self.panel_a.get_path()
        path_b = self.panel_b.get_path()
        # 사용자가 명시적으로 고른 시트를 파일별로 기억 → 다음에 그 파일을 열면 기본 선택.
        for p in (path_a, path_b):
            if p:
                save_last_sheet(p, self._current_sheet)
        if path_a and path_b:
            snap = self._sheet_cache.pop(name, None)
            if snap is not None:
                self._restore_sheet(snap)
                return
            carry = self._sheet_carry.pop(name, None)
            if carry is not None:
                self._post_save_carry = carry      # 다시 읽은 뒤 되살린다 — 그러려면 떠날 때의 키로 열어야 한다
                self._set_key(*carry["key"])
                self._key_auto, self._key_lost = carry["key_auto"], carry["key_lost"]
            self._run_compare()
        elif path_a:
            self._run_preview("a", path_a)
        elif path_b:
            self._run_preview("b", path_b)

    def _stash_sheet(self):
        """병합 준비가 있는 시트를 떠날 때 상태째 둔다 — 돌아오면 그대로, 저장은 함께 쓴다.

        저장 뒤 다시 읽는 중에 떠나면 되살릴 것(_post_save_carry)을 이 시트에 남긴다 — 예전엔 다음
        시트의 비교에 맞지 않아 버려졌다(남은 준비가 조용히 사라졌다)."""
        name = self._current_sheet
        if name is None:
            return
        carry = self._carry_here()
        if carry is not None:
            self._post_save_carry = None
            if carry["staged"] or carry["merged"]:
                self._sheet_carry[name] = carry
            return
        # 키는 지금 매트릭스를 만든 키다 — 키를 바꾸면 준비가 비므로(_recompute_diff) 준비가 있는
        # 동안 둘은 어긋나지 않는다.
        if self._staged and self._diff_matrix:
            self._sheet_cache[name] = self._snapshot()

    def _snapshot(self) -> dict:
        """지금 시트의 상태 전부 — 떠났다가 돌아올 때(_restore_sheet)와 저장한 뒤 이어 갈 때(_carry_from_snap) 쓴다."""
        self._keep_nav_pos()
        return {
            "paths": getattr(self, "_compared_paths", None),
            "stats": getattr(self, "_compared_stats", None),
            "raw": (self._raw_data["a"], self._raw_data["b"]),
            "key": (self._key_row, one_key(self._key_cols), self._key_pos),
            "key_lost": self._key_lost, "key_auto": self._key_auto, "own": self._key_owners(),
            "remembered": self._key_remembered or self._key_chosen == self._key_ctx,
            "excluded": set(self._excluded_cols), "raw_col_match": self._raw_col_match,
            "col_meta": self._diff_col_meta, "matrix": self._diff_matrix,
            "row_meta": self._diff_row_meta, "row_masks": self._row_masks,
            "by_content": self._by_content, "dropped": self._dropped,
            "staged": dict(self._staged), "merged": set(self._merged_cells),
            "undo": list(self._undo_stack),
            "display": (dict(self.panel_a._staged_display), dict(self.panel_b._staged_display)),
            "diff_only": self.diff_only_btn.isChecked(), "flags": dict(self._formula_flags),
            "nav_pos": self._nav_pos, "notes": self._notes,
        }

    def _carry_here(self) -> dict | None:
        """저장 뒤 되살릴 것이 지금 비교한 파일 · 시트의 것이면 그것."""
        carry = self._post_save_carry
        return carry if carry is not None and carry.get("ctx") == self._carry_ctx()[:3] else None

    def _count_holds(self) -> bool:
        """지금 시트를 떠났다가 다시 열어도 변경된 셀 수가 같은가(탭 툴팁).
        읽거나 다시 비교하는 중이면 화면의 수는 옛 키 것이다. 준비가 있어 둔 시트는 그대로 되살아나고, 나머지는
        기억해 둔 제외 열로 연다 — 키를 바꾸면 화면의 제외만 풀리고 기억은 남아 둘이 다를 수 있다."""
        if not self._diff_matrix or self._shown_token != self._diff_token:
            return False
        return (self._current_sheet in self._sheet_cache
                or (self._remembered_excluded_cols(len(self._diff_matrix[0])) or set())
                == self._excluded_cols)

    def _restore_sheet(self, snap):
        """_stash_sheet 으로 둔 시트를 파일을 다시 읽지 않고 그대로 되살린다(3파일과 같다).
        그 사이 파일이 화면 밖에서 바뀌었으면 저장 가드(_changed_outside)가 막는다."""
        self._diff_token += 1            # 떠나기 전 시트의 늦은 결과는 버린다
        self._shown_token = self._diff_token
        self._load_worker = None
        self.status.end_progress(owner=self._read_owner)
        self._drop_value_notes()
        self._notes = snap["notes"]
        self._formula_flag_worker = None
        self._formula_flags = dict(snap["flags"])    # 못 읽고 떠났으면 None — 셀을 고르면 다시 읽는다
        self._formula_flags_requested = None not in self._formula_flags.values()
        self._raw_data["a"], self._raw_data["b"] = snap["raw"]
        self._compared_paths = snap["paths"]
        self._compared_stats = snap["stats"]
        self._stale_after_save = False
        self._set_key(*snap["key"])
        self._key_lost = snap["key_lost"]
        self._key_ctx = (*self._memory_paths(), self._current_sheet)
        self._key_remembered = snap["remembered"]
        self._key_auto = snap["key_auto"]
        self._raw_col_match = snap["raw_col_match"]
        self._excluded_cols.clear()
        self._excluded_cols.update(snap["excluded"])
        for p in (self.panel_a, self.panel_b):
            p.table.set_excluded_cols(self._excluded_cols)
        self._diff_matrix = snap["matrix"]
        self._row_masks = snap["row_masks"]
        self._diff_row_meta = snap["row_meta"]
        self._by_content, self._dropped = snap["by_content"], snap["dropped"]
        self._diff_col_meta = snap["col_meta"]
        self._nav_pos = snap["nav_pos"]  # 매트릭스가 그대로라 자리도 그대로
        self.panel_a._row_meta = snap["row_meta"]
        self.panel_b._row_meta = snap["row_meta"]
        self._merged_cells.clear()       # 제자리 — 모델이 참조로 든다
        self._merged_cells.update(snap["merged"])
        self._staged.clear()
        self._staged.update(snap["staged"])
        self._undo_stack[:] = snap["undo"]   # 매트릭스가 그대로라 좌표도 그대로 — Ctrl+Z 도 시트별로
        for p, shown in zip((self.panel_a, self.panel_b), snap["display"]):
            p._staged_display.clear()
            p._staged_display.update(shown)
        self._refresh_tables()
        self._set_buttons_enabled(True)
        if self.diff_only_btn.isChecked() == snap["diff_only"]:
            self._apply_diff_filter()
        else:
            self.diff_only_btn.setChecked(snap["diff_only"])
        self._show_compared("비교 완료: ", f"  | 병합 준비 셀 {len(self._staged)}개 유지됨")
        if self._notes is None:
            self._start_value_notes()    # 확인하기 전에 떠났던 시트
        self._flush_sheet_diff()
        self._focus_grid()

    def _drop_sheet_state(self):
        """다른 시트에 둔 준비·되살릴 것을 버린다 — 새 파일·F5(물은 뒤)."""
        self._sheet_cache.clear()
        self._sheet_carry.clear()
        carry = self._post_save_carry
        if carry is not None and carry["staged"]:
            carry["staged"] = []          # 병합 표시는 남기고 준비만 버린다

    # ── 저장하지 않은 병합 준비 ─────────────────────────────────────────────────

    def pending_cells(self) -> int:
        """저장하지 않은 병합 준비 칸 수 — 지금 시트 + 떠나 둔 시트 + 저장 뒤 다시 찾을 것."""
        n = len(self._staged)
        n += sum(len(s["staged"]) for s in self._sheet_cache.values())
        n += sum(len(c["staged"]) for c in self._sheet_carry.values())
        carry = self._post_save_carry
        if carry is not None:
            n += len(carry["staged"])
        return n

    def _confirm_discard(self, cells: int | None = None) -> bool:
        """준비 cells 칸(기본: 전부)을 버려도 되나 — 없으면 묻지 않고 True."""
        n = self.pending_cells() if cells is None else cells
        if not n:
            return True
        return confirm.ask_discard(self, confirm.discard_text(n))

    def _confirm_new_files(self, _kind: str = "file") -> bool:
        """경로칸 Enter·끌어 놓기·찾아보기로 이 탭에 새 파일·폴더를 넣기 전(FilePanel.load_guard).
        폴더면 이 탭이 폴더 비교로 바뀌므로 파일과 똑같이 묻는다."""
        if not self._confirm_discard():
            self.status.showMessage(confirm.kept_text("파일 변경이", self.pending_cells()))
            return False
        self._drop_sheet_state()
        return True

    def _preview_only(self, side: str, path: str):
        """파일이 하나만 남았다 — 비교했거나 비교하던 것과, 비운 칸의 표를 지우고 그 파일만 보인다. 이미 이 파일만 보던
        화면이면 그대로 두고 다시 읽는다(지우면 보던 자리와 찾기 입력란의 포커스를 잃는다)."""
        self._compare_after_save = False     # 저장 중에 미뤄 둔 비교는 그만둔다 — 빈 경로와 비교하게 된다
        if self._load_worker is not None or self._diff_matrix or self._preview_data["b" if side == "a" else "a"]:
            self._reset_compare_state()
        self._run_preview(side, path)

    def _preview_saved(self, path: str):
        """저장하는 동안 한 칸을 비워 저장한 파일만 남았다 — 저장하기 전에 읽은 표를 보이고 있으므로 다시 읽는다."""
        paths = {s: p.get_path() for s, p in self.panels.items() if p.get_path()}
        if len(paths) == 1 and path in paths.values():
            self._run_preview(*paths.popitem())

    def _run_preview(self, side: str, path: str):
        """파일 선택 즉시 해당 패널에 원본 데이터를 색상 없이 표시한다."""
        self.refresh_read_only()
        self._diff_token += 1
        self._formula_flag_worker = None
        self._formula_flags_requested = False   # 새 미리보기 — 수식 플래그 지연 로드 재무장
        self._formula_flags = {"a": None, "b": None}
        # 비교 결과가 있으면 비교 상태를 리셋하고 반대쪽 패널도 미리보기로 전환
        if self._diff_matrix:
            self._reset_compare_state()
            other_side = "b" if side == "a" else "a"
            other_path = self.panels[other_side].get_path()
            if other_path:
                self._run_preview(other_side, other_path)

        other_side = "b" if side == "a" else "a"
        if not self.panels[other_side].get_path():
            self._preview_workers[other_side] = None     # 비운 칸의 파일을 읽던 중이면 그만둔다 — 진행 막대가 남는다
        worker = PreviewWorker(side, path, self._current_sheet)
        self._load_worker = None
        ctx = (path, self._current_sheet)
        connect_read(self, worker, lambda: self._preview_workers[side] is worker,
                     lambda s, data: self._on_preview_done(s, data, ctx),
                     error=lambda msg: self._on_preview_error(msg, side), progress=self._read_message,
                     progress_n=self._read_progress)
        self._preview_workers[side] = worker
        worker.start()
        self._read_message(f"{'A' if side == 'a' else 'B'} 파일을 불러오는 중...")

    def _read_message(self, message):
        self.status.showMessage(message, owner=self._read_owner)

    def _read_progress(self, done, total):
        self.status.set_progress(done, total, owner=self._read_owner)

    def _on_preview_error(self, msg, side: str):
        self.status.end_progress(owner=self._read_owner)
        self._preview_data[side] = []
        self.panels[side].preview([])        # 앞 파일의 표를 새 경로 아래에 남기지 않는다
        self._set_find_enabled(any(self._preview_data.values()))
        self.status.showMessage(getattr(msg, "line", "") or f"오류: {msg}")
        QMessageBox.critical(self, "오류", msg)

    def _on_preview_done(self, side: str, data: list[list], ctx=None):
        # 로딩 중 파일/시트가 바뀌었으면(낡은 워커) 무시 — 현재 화면 오염 방지.
        if ctx is not None and ctx != (self.panels[side].get_path(), self._current_sheet):
            return
        self.status.end_progress(owner=self._read_owner)
        self._preview_data[side] = data
        panel = self.panels[side]
        panel._row_meta = []   # 미리보기 모드: row_meta 없음 (행 인덱스 = 원본 인덱스)
        panel.preview(data)
        if data:
            self._set_find_enabled(True)   # 미리보기 상태에서도 Ctrl+F 검색 허용
        rows = len(data)
        cols = max((len(r) for r in data), default=0)
        self.status.showMessage(
            f"{'A' if side == 'a' else 'B'} 파일 불러오기 완료: {rows}행 × {cols}열  "
            "| 비교할 파일을 하나 더 선택하세요."
        )
        self._set_save_btn_state()
        # 미리보기가 떴으니 미뤄둔 시트 탭 색칠 시작(임계 경로 밖).
        self._flush_sheet_diff()

    # ── 수식 플래그 지연 로딩 (그리드 수식 결과 셀 파랑 표시) ──────────────────────

    def _maybe_load_formula_flags(self):
        """셀을 처음 선택하는 순간 수식 여부 플래그를 백그라운드로 로드(지연 로딩).
        훑어보기/폴더 드릴다운으로 안 보는 파일은 파싱하지 않는다(값 표시는 이미 완료됨)."""
        if self._formula_flags_requested:
            return
        if not self._diff_matrix and not (
                self._preview_data["a"] or self._preview_data["b"]):
            return
        if not (self.panel_a.table.selectionModel().hasSelection()
                or self.panel_b.table.selectionModel().hasSelection()):
            return
        self._formula_flags_requested = True
        path_a, path_b = self.panel_a.get_path(), self.panel_b.get_path()
        if not path_a and not path_b:
            return
        w = FormulaFlagWorker(path_a, path_b, self._current_sheet)
        ctx = (path_a, path_b, self._current_sheet)
        connect_read(self, w, lambda: self._formula_flag_worker is w,
                     lambda a, b: self._on_formula_flags_loaded(a, b, ctx))
        self._formula_flag_worker = w
        w.start(QThread.LowestPriority)

    def _on_formula_flags_loaded(self, a_flags: list, b_flags: list, ctx=None):
        # 로딩 중 파일/시트가 바뀌었으면(낡은 워커) 무시 — 다른 시트 좌표가 잘못 칠해지는 것 방지.
        if ctx is not None and ctx != (
                self.panel_a.get_path(), self.panel_b.get_path(), self._current_sheet):
            return
        # 원본 행 인덱스 기준이라 키 열 변경으로 재계산돼도 유효 — 뷰에 보관 후
        # 모델에 반영한다(키 변경 시 _refresh_tables가 다시 적용).
        self._formula_flags["a"] = a_flags or set()
        self._formula_flags["b"] = b_flags or set()
        self._apply_formula_flags()
        self._redraw_status()     # 준비 안내가 아직 떠 있으면 수식 수를 넣어 고쳐 쓴다

    def _apply_formula_flags(self):
        """보관 중인 수식 플래그를 양쪽 모델에 반영(그리드 파랑 폰트 갱신)."""
        if self._formula_flags["a"]:
            self.panel_a.table.model().set_formula_flags(self._formula_flags["a"])
        if self._formula_flags["b"]:
            self.panel_b.table.model().set_formula_flags(self._formula_flags["b"])

    # ── 비교 ──────────────────────────────────────────────────────────────────

    def _on_refresh_shortcut(self):
        """F5 단축키 — 새로고침 버튼이 활성 상태일 때만 동작."""
        if self.refresh_btn.isEnabled():
            self._run_refresh()

    def _run_refresh(self):
        """새로고침 버튼 · F5 — 경로칸에 적어 둔 경로로 다시 읽는다."""
        # 다시 읽으면 준비는 사라진다(좌표가 새 파일 것) — 있으면 먼저 묻는다(검수 merge_save-05).
        if not self._confirm_discard():
            self.status.showMessage(confirm.kept_text("새로고침이", self.pending_cells()))
            return
        for p in self.panels.values():
            p.accept_typed()
        self._reread()
        self.title_changed.emit()

    def _reread(self):
        """받아들인 두 파일을 다시 읽는다 — 파일이 바뀌어 저절로 다시 비교할 때는 적다 만 경로를 열지 않는다."""
        self._drop_sheet_state()
        # 새로고침은 디폴트(자동너비+MAX_AUTO_COL_WIDTH_PX 상한) 상태로 복귀시킨다.
        # 세션 중 사용자가 헤더를 드래그해 늘려놓은 열/행 크기도 함께 리셋되어야
        # populate() 종료부의 _apply_user_sizes() 분기를 건너뛴다.
        for tbl in (self.panel_a.table, self.panel_b.table):
            tbl._user_col_widths.clear()
            tbl._user_row_heights.clear()

        # 디스크의 시트 구성이 바뀌었을 수 있으므로 탭 재구성(현재 시트 유지 시도).
        self._rebuild_sheet_tabs()

        path_a = self.panel_a.get_path()
        path_b = self.panel_b.get_path()
        if path_a and path_b:
            self._run_compare()
        elif path_a or path_b:
            self._preview_only(*(("a", path_a) if path_a else ("b", path_b)))
        else:
            # 두 칸을 비우고 새로고침 — 읽던 것도 그만둔다(두면 진행 막대가 끝나지 않는다)
            self._diff_token += 1
            self._compare_after_save = False
            self._load_worker = None
            self._preview_workers = {"a": None, "b": None}
            self.status.end_progress(owner=self._read_owner)
            self._reset_compare_state()
            self.refresh_read_only()
            self.status.showMessage("비교할 파일을 선택하세요.")

    def _run_compare(self):
        # 저장이 도는 중이면 **끝난 뒤에** 비교한다 — 저장 전 파일을 읽은 비교가 저장 결과와 섞이면,
        # 지운 행 기준 좌표로 다음 저장이 다른 행을 덮었다(검토 실측). 그 자리에서 기다리면 남은
        # 저장 시간 동안 화면 전체가 멈췄다(검토 실측: 3만 행 31초). 비교마다 세대를 매겨, 저장 완료
        # 처리가 자기가 시작된 비교에만 반영되게 한다(_on_staged_saved).
        self._compare_gen = getattr(self, "_compare_gen", 0) + 1
        if getattr(self, "_save_in_flight", False):
            self._compare_after_save = True
            self.status.showMessage("저장 중입니다. 완료되면 비교를 시작합니다.")
            return
        self._compare_after_save = False
        path_a = self.panel_a.get_path()
        path_b = self.panel_b.get_path()
        if not path_a and not path_b:
            QMessageBox.warning(self, "알림", "비교할 파일을 선택하세요.")
            return
        self.refresh_read_only()

        self._set_buttons_enabled(False)
        self._diff_token += 1
        self._drop_value_notes()
        self._formula_flag_worker = None
        self._formula_flags_requested = False   # 새 비교 — 수식 플래그 지연 로드 재무장
        self._formula_flags = {"a": None, "b": None}
        self._merged_cells.clear()   # 제자리 비우기 — 선언부 주석 참조
        self._staged.clear()         # 〃
        self._undo_stack.clear()     # 새 비교 — 옛 좌표 항목은 무효
        self._diff_matrix = []
        self._raw_data = {"a": [], "b": []}      # 읽는 동안 키를 바꿔도 앞 시트의 원본으로 비교하지 않게
        self._row_masks = []
        self._diff_row_meta = []   # 미리보기 잠금 해제
        self._diff_col_meta = None
        self._nav_pos = None
        self._excluded_cols.clear()
        self.panel_a.table.set_excluded_cols(self._excluded_cols)
        self.panel_b.table.set_excluded_cols(self._excluded_cols)
        self._read_message("파일을 불러오는 중...")

        self._preview_workers = {"a": None, "b": None}
        worker = LoadWorker(path_a, path_b, self._current_sheet)
        self._load_worker = worker
        ctx = (path_a, path_b, self._current_sheet)
        # 읽기 **전에** 파일 상태를 떠 둔다 — 읽는 도중에 바뀌어도 저장 때 다르게 잡힌다(F2 가드).
        stats = (_file_stat(path_a), _file_stat(path_b))
        connect_read(self, worker, lambda: self._load_worker is worker,
                     lambda a, b: self._on_loaded(a, b, ctx, stats), error=self._on_error,
                     progress=self._read_message, progress_n=self._read_progress)
        worker.start()

    def _on_loaded(self, a_data, b_data, ctx=None, stats=None):
        # 로딩 중 파일/시트가 바뀌었으면(낡은 워커) 무시.
        if ctx is not None and ctx != (
                self.panel_a.get_path(), self.panel_b.get_path(), self._current_sheet):
            return
        self._raw_data["a"] = a_data
        self._raw_data["b"] = b_data
        # 실제로 비교한 두 파일 — 저장·저장 뒤 다시 읽기의 기준이다.
        self._compared_paths = (ctx[0], ctx[1]) if ctx is not None else None
        # 그 두 파일을 읽을 때의 (수정 시각, 크기) — 저장 전에 다르면 화면 밖에서 바뀐 것이다.
        # 바뀐 파일에 옛 행 번호로 쓰면 다른 행을 덮는다(검수 formats-02 · folder-04).
        self._compared_stats = stats
        self._external_note = ""
        self._stale_after_save = False
        # 이 파일에 기억해 둔 키가 있으면 먼저 적용한다 — 전역 키 하나로 모든 파일을 비교하면
        # 그 열이 키가 아닌 파일에서 대부분의 행이 키로 맞춰지지 않는다. 저장한 뒤라면 보던 키를 잇는다.
        carry, moved = self._carry_here(), False
        if carry is not None and (carry["files"] is None or _changed_since(carry["stats"], stats)):
            # 저장한 뒤 외부에서 바뀐 파일이다 — 열 번호로 이으면 끼거나 빠진 열만큼 밀린 열이 키가 되고 준비도 옆 열에
            # 걸린다. 키는 기억한 이름으로 찾고, 남아 있던 준비는 풀고 알린다(_on_diff_ready)
            self._post_save_carry, carry = {**carry, "files": None}, None
        if carry is not None and carry["key"] == (self._key_row, one_key(self._key_cols), self._key_pos):
            moved = self._key_after_save(carry)
        else:
            self._apply_remembered_key()
        # 키 열이 현재 데이터 폭을 벗어나면(예: 넓은 시트→좁은 시트) 기본(A열)으로 리셋 —
        # 그대로 두면 모든 행이 빈 키가 되어 키로 맞춰지지 않는다.
        # (자동 리셋은 전역 저장하지 않는다 — 사용자 조작만 저장.)
        ncols = max(self._widths())
        # JSON 의 표 밖 값 열은 키가 될 수 없다 — 셈에 넣으면 그 열이 키로 남아 모든 레코드가 빠진다.
        keyable = max(max((len(r) for r in d), default=0) - bool(getattr(d, "extra_rows", 0))
                      for d in (a_data, b_data))
        # 열 짝에서 찾은 키(묶은 키 · 저장한 뒤 이어 가는 키)는 화면 열 번호가 파일 폭보다 클 수 있다(한쪽 전용 열이 끼어).
        if not moved and (len(self._key_cols) == 1 or self._key_pos) and keyable and any(c >= keyable for c in self._key_cols):
            self._set_key(self._key_row, 0)
            self.status.showMessage("키 열이 시트 범위를 벗어나 A열로 초기화되었습니다.")
        # 키 행(헤더 행)이 현재 시트 행 수를 벗어나면 기본(1행)으로 리셋.
        nrows = max(len(a_data), len(b_data))
        if self._key_row > 0 and nrows and self._key_row >= nrows:
            self._key_row = 0
            self.panel_a.table.set_key_row(0)
            self.panel_b.table.set_key_row(0)
            self.status.showMessage("키 행이 시트 범위를 벗어나 1행으로 초기화되었습니다.")
        # 열 매칭은 **여기서 한 번만** 계산한다(키와 무관). 워커도 이 값을 받아 쓰므로
        # 화면과 계산이 어긋날 여지가 없다. 기억한 키가 없으면 머리글 행도 여기서 찾는다.
        self._raw_col_match = self._apply_auto_key(a_data, b_data)
        if moved:
            # 새 머리글로 — 두면 새로고침하거나 다른 파일과 열 때 키를 잃는다. 그사이 다른 탭에서 바꾼 기억은 덮지 않는다
            self._remember_key([i for i, mem in carry["own"].items()
                                if load_sheet_keys2(self._memory_paths()[i], self._current_sheet) == mem])
        # 기억해 둔 키를 이름으로 되찾는다 — 번호 기억(_apply_remembered_key)보다 우선.
        self._apply_remembered_key_name()
        # 기억해 둔 제외 열 복원 — **키가 확정된 뒤**여야 한다(키 열은 제외 불가라
        # 걸러내야 하고, 위의 범위 초과 리셋·이름 복원으로 키가 바뀔 수 있다).
        self._apply_remembered_excluded(ncols)
        # 비교(compute_diff)와 O(R×C) 카운트는 DiffWorker(백그라운드)에서 — 대형 데이터에서
        # 로드 직후 UI 프리즈를 없앤다. 결과는 _on_diff_ready로 돌아온다.
        self._start_diff("load")

    def _start_diff(self, mode: str):
        """A/B 비교와 무거운 카운트 스캔을 DiffWorker에 위임한다.
        mode='load'=최초 비교(디폴트 필터 ON·드롭 경고), 'recompute'=키 변경 재계산."""
        self._drop_value_notes()
        self._read_message("비교하는 중...")
        self.status.begin_busy(owner=self._read_owner)   # DiffWorker는 진행 숫자가 없어 불확정 표시
        self._diff_token += 1
        token = self._diff_token
        col_meta = self._effective_col_meta()
        # JSON 의 표 밖 항목은 경로를 첫 키 열에 보인다(행 순서로 비교하면 첫 열)
        first = self._key_cols[0] if self._key_cols else 0
        keys = col_meta[first] if col_meta else (first, first)
        for side, col in zip("ab", keys):
            self._raw_data[side] = with_extra_keys(self._raw_data[side], col)
        w = DiffWorker(
            self._raw_data["a"], self._raw_data["b"],
            one_key(self._key_cols), self._key_row, set(self._excluded_cols),
            # 키를 바꿔 재비교할 때도 다시 센다 — 안 그러면 키를 고쳤는데도 옛 경고가
            # 남는다. 비용은 O(행)으로 실측 8 ms(11,289행).
            token, mode, want_dropped=True,
            col_meta=col_meta,
        )
        connect_read(self, w, lambda: self._diff_token == token, self._on_diff_ready,
                     error=self._on_error)
        self._diff_worker = w
        w.start()

    def _on_diff_ready(self, token, matrix, row_meta, col_meta, row_masks,
                       _changed, dropped, mode, by_content=None):
        # 낡은 결과(빠른 연속 키 변경/새 비교로 토큰이 밀림) 폐기.
        if token != self._diff_token:
            return
        self.status.end_progress(owner=self._read_owner)
        self._shown_token = token
        self._diff_matrix = matrix
        self._row_masks = row_masks   # 매트릭스와 같은 시점의 파생 상태 — 항상 함께 갱신
        self._diff_row_meta = row_meta
        self._diff_col_meta = col_meta
        self._nav_pos = None             # 다시 비교하는 동안 옛 표에서 기억한 자리일 수 있다
        self._by_content, self._dropped = by_content or set(), dropped
        self.panel_a._row_meta = row_meta
        self.panel_b._row_meta = row_meta
        # 저장 뒤 다시 비교한 결과에만 건다. 어떤 결과든 도착하면 carry 는 소비한다 — 남겨 두면
        # 다음에 오는 다른 시트·파일의 비교에 붙는다.
        carry, carry_note = self._carry_here(), ""
        if (carry is not None and mode == "load" and (carry["key"][0], carry["files"])
                == (self._key_row, file_keys(col_meta, one_key(self._key_cols)))):
            carry_note = self._apply_post_save_carry()
        else:
            # 키 열이 바뀌는 등 이어 붙일 수 없다 — 남아 있던 병합 준비가 풀린 것을 알린다
            if carry is not None:
                carry_note = _released_note(carry["lost"] + len(carry["staged"]))
            self._post_save_carry = carry = None
        self._refresh_tables()   # populate + 수식플래그 + _apply_diff_filter
        self._set_buttons_enabled(True)
        if mode == "load":
            # 비교 완료 시 디폴트로 "변경 행만 보기" ON.
            # 이미 ON이면 toggled가 안 나오므로 _apply_diff_filter를 직접 호출.
            # 저장 뒤 다시 비교한 것이면 사용자가 보던 필터 상태를 그대로 둔다.
            want = carry["diff_only"] if carry is not None else True
            if self.diff_only_btn.isChecked() == want:
                self._apply_diff_filter()
            else:
                self.diff_only_btn.setChecked(want)
            self._show_compared("비교 완료: ", carry_note)
            self._focus_grid()
        else:
            self._show_compared(f"키: {self._key_anchor_label()}  | ", carry_note)
        self._start_value_notes()
        # 첫 결과가 화면에 떴으니 미뤄둔 시트 탭 색칠을 이제 시작(임계 경로 밖).
        self._flush_sheet_diff()

    # ── 키 열 변경 ────────────────────────────────────────────────────────────

    def _memory_paths(self) -> list:
        return [p for p in (self.panel_a.get_path(), self.panel_b.get_path()) if p]

    def _legacy_applies(self, path: str, field: str) -> bool:
        """옛 **파일 단위** 기억(last_keys · last_excluded)을 지금 시트에 이어 쓸까.

        파일 단위 기억은 시트를 가리지 않아 한 시트의 키가 다른 시트로 번졌다(검수 실측). 그래서
        그 파일에 시트별 기억이 하나도 없을 때만, 그리고 그 파일의 첫 데이터 시트('!' 로 시작하지 않는 첫
        시트, 시트가 하나면 그 시트)에만 이어 쓴다(_legacy_target_sheet). 키는 그 이름의 열이 그 시트
        머리글에 있을 때만 이어 쓴다. 이어 쓰면 그 시트의 기억으로 옮기고 여러 시트 파일이면 파일 단위
        기억을 지우므로(호출부) 한 번만 일어난다."""
        if has_sheet_memory(path, field):
            return False
        if len(self._sheet_names) <= 1:
            return True
        return self._current_sheet == self._legacy_targets.get(os.path.abspath(path))

    def _sheet_key_memory(self):
        """지금 시트에 기억한 키 (행, 열 튜플, 이름 튜플 | None) — A 파일 먼저, 없으면 B. 없으면 None.
        이름이 None 이면 자리로 고른 키다(load_sheet_keys2)."""
        sheet = self._current_sheet
        paths = self._memory_paths()
        mems, own = self._key_memories()
        if mems[own] is not None:
            return mems[own]
        for p in paths:
            if not self._legacy_applies(p, "last_sheet_keys"):
                continue
            kk = load_last_key(p)
            if kk is None:
                continue
            mem = (kk[0], kk[1], load_last_key_name(p) or "")
            if len(self._sheet_names) > 1 and mem[2] and not self._header_has(mem[0], mem[2]):
                continue                 # 그 이름의 열이 이 시트 머리글에 없다 — 다른 시트에서 고른 키
            save_sheet_key2(p, sheet, *mem)            # 이 시트의 기억으로 옮긴다(한 번만)
            if len(self._sheet_names) > 1:
                forget_last_key(p)       # 여러 시트 파일 — 시트 기억이 밀려나도 다시 번지지 않게
            return mem[0], key_cols(mem[1]), (mem[2],)
        return None

    def _key_memories(self) -> tuple:
        """두 파일이 이 시트에 기억한 키 [A, B] 와 그 가운데 따를 쪽(0 A · 1 B) — A 가 먼저, 없으면 B. 키 행이 없는 파일(빈
        시트)의 묶은 키는 견줄 열 이름이 없으므로, 상대 파일에 키 행과 기억이 있으면 그쪽을 따른다."""
        mems = [load_sheet_keys2(p, self._current_sheet) if p else None
                for p in (self.panel_a.get_path(), self.panel_b.get_path())]
        a, b = mems
        named = a is not None and a[2] is not None and len(a[1]) > 1
        away = b is not None and (a is None or named and not self._has_row(0, a[0]) and self._has_row(1, b[0]))
        return mems, int(away)

    def _has_row(self, side: int, row: int) -> bool:
        return row < len(self._raw_data["ab"[side]])

    def _header_has(self, row: int, name: str) -> bool:
        """row 행(머리글) 어딘가에 name 이 있나 — A·B 어느 쪽이든(앞뒤 공백 무시)."""
        for d in (self._raw_data["a"], self._raw_data["b"]):
            if 0 <= row < len(d) and any(name_text(v) == name for v in d[row]):
                return True
        return False

    def _remember_key(self, sides=None):
        """지금 키 위치를 **파일+시트별로** 기억한다(A/B 각각).

        키는 오래도록 전역 하나였다 — 한 파일에서 B열을 키로 잡으면 그 뒤 모든 파일이
        B열로 비교돼, B가 키가 아닌 파일에서 중복 키로 수천 행이 조용히 빠졌다. 파일 단위로
        바꾼 뒤에도 같은 일이 시트 사이에서 일어났다 — 한 시트의 키(ItemID)가 그 열을 외래 키로
        가진 다른 시트의 키가 됐다(검수 실측). 그래서 시트별로 기억한다.
        파일 단위 기억(last_keys)도 함께 남긴다 — 3파일이 시트 하나뿐인 파일에서 읽는다.
        묶은 키(여러 열)는 파일 단위에 남기지 않고 지운다 — 3파일은 키가 한 열이라, 대표 열만 남기면 고르지 않은
        키로 자동 병합이 돈다. 묶은 키는 파일마다 **그 파일의** 열 번호와 머리글로 적는다 — 빌려 적은 이름은 그 파일의
        다른 열을 가리킬 수 있다. 자리로 고른 키(_key_pos)는 이름 없이 자리만 적는다.
        사용자가 바꾼 때와, 함께 저장한 머리글로 키의 이름이 바뀐 때(sides — _key_owners)에만 기록한다.
        """
        cm = self._effective_col_meta()
        shown = self._display_header_names(cm)
        name = shown[self._key_cols[0]] if len(self._key_cols) == 1 and self._key_cols[0] < len(shown) else ""
        files = file_keys(cm, one_key(self._key_cols))
        single = len(self._sheet_names) <= 1
        if len(self._key_cols) > 1 and not self._key_pos:
            # 새로 고른 키는 두 파일에 같은 차례로 적는다(적힌 순서가 짝이다). 고쳐 적을 때는 파일마다 제 순서를 지킨다 —
            # 두 기억이 서로 다른 비교에서 왔을 수 있다
            mems, own = self._key_memories()
            orders = [_keep_order(files[side], self._cols_in_file(side, *m))
                      if m and m[0] == self._key_row and m[2] else None for side, m in enumerate(mems)]
            if sides is None:
                orders = [orders[own] or orders[1 - own]] * 2
            files = tuple(tuple(f[i] for i in order or range(len(f))) for f, order in zip(files, orders))
        self._key_auto = False
        self._key_chosen = (*self._memory_paths(), self._current_sheet)
        for side, path in enumerate((self.panel_a.get_path(), self.panel_b.get_path())):
            if not path or sides is not None and side not in sides:
                continue
            cols, names = self._key_cols, (name,)
            if self._key_pos:
                names = None
            elif len(cols) > 1:
                if not self._has_row(side, self._key_row):
                    # 빈 시트에는 열 이름이 없다 — 빈 이름으로 적으면 다른 파일과 열 때 아무 열이나 맞는다. 새로 고른 키라면
                    # 앞서 고른 키도 지운다(두면 다시 열 때 그 키로 돌아간다)
                    if sides is None:
                        forget_sheet_key2(path, self._current_sheet)
                        forget_last_key(path)
                    continue
                cols, ids = files[side], self._file_ids(side)
                names = tuple(ids[c] for c in cols)
            save_sheet_keys2(path, self._current_sheet, self._key_row, cols, names)
            if single and len(self._key_cols) < 2:
                save_last_key(path, self._key_row, one_key(self._key_cols), name)
            else:
                # 여러 시트 파일(과 묶은 키)에는 파일 단위 기억을 남기지 않는다 — 시트 기억(상한 300)이 먼저 밀려나면
                # 남은 파일 기억(상한 50)이 되살아나 다른 시트로 번졌다(검수 보완 F7).
                forget_last_key(path)
        self._key_lost = ()

    def _key_owners(self) -> dict:
        """기억이 **지금 키**를 가리키는 파일들 {0 A · 1 B: 그 기억} — 저장으로 머리글이 바뀌면 이 파일의 기억만 고쳐 적는다."""
        cm = self._diff_col_meta
        if not self._key_cols or self._key_pos or (self._raw_col_match and not cm) or self._shown_token != self._diff_token:
            return {}                        # 열 이름이 아니라 자리로 견주는 화면이거나, 화면의 표가 아직 옛 키의 것이다
        files, out = file_keys(cm, one_key(self._key_cols)), {}
        for side, p in enumerate((self.panel_a, self.panel_b)):
            mem = load_sheet_keys2(p.get_path(), self._current_sheet)
            if not mem or mem[0] != self._key_row or not mem[2] or len(mem[1]) != len(self._key_cols):
                continue
            if (self._named_col(mem[1][0], mem[2][0]) == self._key_cols[0] if len(mem[1]) == 1
                    else set(self._cols_in_file(side, *mem)) == set(files[side])):
                out[side] = mem
        return out

    def _key_after_save(self, carry) -> bool:
        """저장한 뒤 다시 읽은 화면의 키 — 보던 키를 그대로 잇는다. 기억도 이름도 보지 않는다: 함께 저장한 머리글이 키의
        이름을 옆 열로 옮겨 놓았을 수 있다. 열 짝이 달라져 화면 번호가 밀렸으면 같은 파일 열을 찾아 옮기고(→ True),
        묶은 키를 찾지 못하면 ⚠ 를 붙여 자동 키로 연다."""
        row, _kc, by_pos = carry["key"]
        self._key_ctx = (*self._memory_paths(), self._current_sheet)
        self._key_pairs, self._key_mem_name, self._key_remembered = None, "", carry["remembered"]
        files, keep = [key_cols(k) for k in carry["files"]], carry["keep"]
        if by_pos or not (carry["own"] or len(files[keep]) > 1):
            return False                     # 자리로 고른 키 · 기억하지 않은 한 열은 번호 그대로다
        cols, split = self._find_key_cols(row, files, keep), set()
        if cols:
            # 저장으로 열 짝이 달라져 키이던 두 열이 갈라졌으면, 쓰지 않은 파일의 열만 따라가 다른 열이 키가 된다
            real, was = self._both_sided(self._key_pairs), set(zip(*files))
            split = {real[c][keep] for c in cols if real[c] not in was}
        if cols and not split:
            self._set_key(row, cols)
            return True
        if len(files[keep]) > 1:
            ids, lost = dict(enumerate(self._file_ids(keep, row))), sorted(split) or files[keep]
            self._lose_key(self._missing_names(row, keep, lost, [ids.get(c, "") for c in lost]))
        return False

    def _apply_remembered_key(self):
        """이 시트에 기억된 키를 적용한다 — 없으면 전역 기본 키.

        A/B 중 먼저 기억이 있는 쪽을 따른다 — 같은 이름의 두 빌드를 비교하는 것이
        보통이라 둘의 기억은 대개 같다. 기억이 없는 시트는 **앞 시트의 키를 물려받지 않는다**
        (그 열이 외래 키인 시트에서 행 대부분이 빠졌다).

        묶은 키와 자리로 고른 키는 **적용하기 전에** 모두 찾아 본다(_find_remembered). 하나라도 없으면 기억이 없는
        시트처럼 연다 — 기억은 지우지 않으므로 열이 돌아오면 되살아난다."""
        mem, here = self._sheet_key_memory(), (*self._memory_paths(), self._current_sheet)
        last, self._key_ctx = self._key_ctx, here
        self._key_lost, self._key_pairs, self._key_mem_name = (), None, ""
        self._key_remembered = mem is not None
        if mem and (mem[2] is None or len(mem[1]) > 1):
            cols, lost = self._find_remembered(*mem)
            if lost:
                self._lose_key(lost)
                return
            self._set_key(mem[0], cols, mem[2] is None)
        elif mem:
            self._key_mem_name = mem[2][0] if mem[2] else ""
            self._set_key(*mem[:2])
        elif self._key_auto or last not in (None, here):      # 저절로 찾은 키는 다시 찾는다
            self._set_key(*load_key_prefs())
        # 나머지는 지금 키 그대로 — 같은 시트를 다시 읽거나(F5), 처음이라 지금 키가 곧 전역 기본(생성 때 읽음)이다.
        self._key_auto = False

    def _lose_key(self, lost: tuple):
        """기억한 키 열(lost)을 찾지 못했다 — 기억이 없는 시트처럼 머리글부터 다시 찾고(_apply_auto_key), 상태바에 알린다."""
        self._key_lost, self._key_remembered, self._key_chosen, self._key_auto = lost, False, None, False
        self._set_key(*load_key_prefs())

    def _widths(self) -> tuple:
        """두 파일의 열 수 (A, B). 한쪽이 빈 시트면 다른 쪽과 같다고 본다 — 견줄 열이 없는 것이지 한쪽에만 있는 열이 아니다."""
        a, b = (max((len(r) for r in self._raw_data[s]), default=0) for s in "ab")
        return a or b, b or a

    def _both_sided(self, pairs) -> dict:
        """열 짝에서 두 파일에 **실제로** 있는 열 {화면 열: (A 열, B 열)} — match_columns 는 이름 없는 꼬리 열을 파일에 없는
        열과도 짝짓는다. pairs 가 없으면 자리끼리 짝이다."""
        wa, wb = self._widths()
        return {c: (a, b) for c, (a, b) in enumerate(pairs or [(c, c) for c in range(min(wa, wb))])
                if a is not None and b is not None and a < wa and b < wb}

    def _file_ids(self, side: int, row=None) -> list:
        """side 파일의 열마다의 이름(_header_ids) — 머리글보다 넓은 열도 이름이 빈 열로 센다."""
        head = self._header_rows(row)[side]
        return _header_ids(head + [""] * (self._widths()[side] - len(head)))

    def _cols_in_file(self, side: int, row: int, cols: tuple, names: tuple) -> tuple:
        """기억한 묶은 키(cols · names)의 그 파일 열 번호 — 못 찾은 열은 None. 이름이 똑같은 열만 찾은 것이다. 이름이 빈 열은
        자리까지 같아야 한다 — 머리글을 채우고 비우는 동안 '몇 번째 빈 칸' 은 쉽게 다른 열을 가리킨다."""
        if not self._has_row(side, row):
            return (None,) * len(cols)
        at = {n: c for c, n in enumerate(self._file_ids(side, row))}
        return tuple(at.get(n) if _plain(n) or at.get(n) == c else None for c, n in zip(cols, names))

    def _find_remembered(self, row: int, cols: tuple, names: tuple | None) -> tuple:
        """기억한 묶은 키나 자리로 고른 키 → (화면 열, 못 찾은 열 이름들). 하나라도 못 찾으면 키를 쓰지 않는다.
        기억의 주인은 A, A 에 기억이 없으면 B 다. 주인의 것을 못 찾았다고 다른 파일의 기억으로 넘어가지 않는다 — 다른
        비교에서 고른 키일 수 있다. 두 파일의 기억이 같은 열을 가리키면 그 짝이 먼저다. 이름이 같은 두 기억이 서로 다른
        열을 가리키면 찾지 못한 것으로 본다."""
        if names is None:
            width = min(self._widths())
            return cols, tuple(f"{get_column_letter(c + 1)}열" for c in cols if c >= width)
        mems, own = self._key_memories()
        found = [self._cols_in_file(side, *m) if m and m[0] == row and m[2] and len(m[1]) > 1 else (None,)
                 for side, m in enumerate(mems)]
        hit = self._find_key_cols(row, [None if None in f else f for f in found], own)
        mate = mems[1 - own]
        if hit and mate and mate[0] == row and mate[2] and len(mate[1]) > 1 and self._has_row(1 - own, row):
            # 기억한 이름이 같으면 함께 고른 키다 — 그 파일의 기억이 다른 열을 가리키면 짝이 된 열은 고른 열이 아니다. 머리글이
            # 서로 다른 짝(Store / Shop)은 자리로만 이어진 것이라, 그 파일의 기억과도 맞아야 한다
            real, ids = self._both_sided(self._key_pairs), [self._file_ids(side, row) for side in (0, 1)]
            by_place = any(_plain(ids[0][real[c][0]]) != _plain(ids[1][real[c][1]]) for c in hit)
            # 짝은 적힌 순서로 견준다. 다른 비교에서 온 기억은 순서가 다를 수 있어, 이름이 같은 열끼리 먼저 맞춘 짝도 본다
            left, order, rest = list(range(len(mate[2]))), [], []
            for i, n in enumerate(names):
                k = next((k for k in left if _plain(mate[2][k]) == _plain(n)), None)
                if k is None:
                    rest.append(i)
                else:
                    left.remove(k)
                    order.append((i, k))
            same, mine, theirs = not rest and not left, found[own], found[1 - own]
            chosen = [set(zip(mine, theirs)), {(mine[i], theirs[k]) for i, k in (*order, *zip(rest, left))}]
            if (same or by_place) and {(real[c][own], real[c][1 - own]) for c in hit} not in chosen:
                hit = None
        return hit, () if hit else self._missing_names(row, own, cols, names)

    def _find_key_cols(self, row: int, files: list, own: int) -> tuple | None:
        """파일마다의 키 열(files, 모르면 None)이 가리키는 화면 열 — 두 파일의 열이 짝인 것을 먼저, 없으면 own 파일의
        열만으로. 모두 양쪽 파일에 있는 열 짝만 쓰고, 그 짝을 _key_pairs 에 둔다(화면도 그 짝으로 맞춘다)."""
        if files[own] is None:
            return None
        for want in (files, [f if side == own else None for side, f in enumerate(files)]):
            for pairs in self._key_layouts(row):
                real = self._both_sided(pairs)
                # 고른 순서대로 견준다 — 열의 모임만 보면 서로의 짝이 엇갈린 것도 같아 보인다
                hits = [[{t[side]: c for c, t in real.items()}.get(k) for k in f] for side, f in enumerate(want) if f]
                if hits[0] == hits[-1] and None not in hits[0]:
                    self._key_pairs = pairs
                    return tuple(sorted(hits[0]))
        return None

    def _key_layouts(self, row: int):
        """그 키 행으로 맞춘 열 짝들 — 이름 짝, 다음은 저절로 찾은 머리글 화면의 짝(그 화면에서 고른 키는 여기에만 맞을 수 있다)."""
        a, b = self._raw_data["a"], self._raw_data["b"]
        yield match_columns(a, b, row)
        auto_row, _col, pairs = auto_key(a, b)
        if auto_row == row:
            yield pairs

    def _missing_names(self, row: int, side: int, cols, names) -> tuple:
        """기억한 묶은 키(cols · names)에서 side 파일에 없거나 한쪽 파일에만 있는 열의 이름 — 안내에 쓴다. 이름이 비었으면 열 문자."""
        pairs = match_columns(self._raw_data["a"], self._raw_data["b"], row)
        real = {t[side] for t in self._both_sided(pairs).values()}
        labels = [_plain(n) or f"{get_column_letter(c + 1)}열" for c, n in zip(cols, names)]
        found = self._cols_in_file(side, row, cols, names)
        return tuple(x for x, f in zip(labels, found) if f not in real) or tuple(labels)

    def _set_key(self, row: int, cols, by_pos: bool = False):
        """키를 정하고 두 표에 표시한다. cols 는 화면 열 번호나 그 묶음(-1 · () 는 행 순서), by_pos 는 _key_pos."""
        self._key_row, self._key_cols, self._key_pos = row, tuple(sorted(key_cols(cols))), by_pos
        self._show_key()

    def _show_key(self):
        """두 표의 키 표시를 지금 키로 맞춘다."""
        for p in (self.panel_a, self.panel_b):
            p.table.set_key_row(self._key_row)
            p.table.set_key_cols(self._key_cols)

    @property
    def _key_col(self) -> int:
        """첫 키 열(없으면 -1). 대입하면 그 한 열만 키가 된다(표의 표시는 바꾸지 않는다 — _set_key)."""
        return self._key_cols[0] if self._key_cols else -1

    @_key_col.setter
    def _key_col(self, col: int):
        self._key_cols, self._key_pos = key_cols(col), False

    def _apply_auto_key(self, a_data, b_data):
        """기억하거나 고른 키가 없는 시트는 머리글 행을 찾아 키로 쓴다(header_row) → 그 키 행의 열 짝.

        저장 뒤 다시 읽을 때는 키 행을 그대로 둔다 — 되살릴 준비 · 병합 표시가 그 키로 붙인 이름이다."""
        was_auto, self._key_auto = self._key_auto, False
        if (self._key_remembered or self._key_chosen == self._key_ctx or load_key_prefs() != (0, 0)
                or (not was_auto and (self._key_row, self._key_cols) != (0, (0,)))):
            return self._key_pairs or match_columns(a_data, b_data, self._key_row)
        row, col, pairs = auto_key(a_data, b_data)
        carry = self._carry_here()
        if carry is not None and carry["key"][0] == self._key_row != row:
            self._key_auto = was_auto
            return match_columns(a_data, b_data, self._key_row)
        self._key_auto = (row, col) != (0, 0)
        self._set_key(row, col)
        return pairs

    def _key_anchor_label(self) -> str:
        """상태바에 쓸 키 위치 — 열을 맞춘 비교에서는 두 파일의 키 열 번호가 다르다.

        화면 열 번호 하나만 찍으면 둘 중 한쪽에는 거짓말이 된다. 다르면 둘 다 보여 준다.
        """
        if not self._key_cols:
            return "행 순서(키 없음)"
        row, a, b = f"{self._key_row + 1}행", *self._key_letters()
        if a == b:
            return f"{row} {a}열"
        if len(self._key_cols) > 1:
            return f"{row} A: {a}열 / B: {b}열"
        return f"{row} A:{a}열 / B:{b}열"

    def _key_letters(self) -> tuple:
        """키 열의 문자 (A 파일, B 파일) — 'A, C' 처럼. 그 파일에 없는 열은 '-'."""
        cm = self._diff_col_meta or ()
        pairs = [cm[c] if c < len(cm) else (c, c) for c in self._key_cols]
        return tuple(", ".join("-" if t[i] is None else get_column_letter(t[i] + 1) for t in pairs)
                     for i in (0, 1))

    def _key_note(self) -> str:
        """파일을 연 뒤에 붙는 키 안내 — 기억한 키 열을 못 찾았거나, 여러 열을 묶어 비교했을 때만."""
        if self._key_lost:
            now = f"{self._key_anchor_label()}을 키로" if self._key_cols else "행 순서로"
            return f"  | ⚠ 키 열을 찾을 수 없음: {', '.join(self._key_lost)}({now} 비교함)"
        if len(self._key_cols) < 2:
            return ""
        a, b = self._key_letters()
        return f"  | 키 열: {a}" if a == b else f"  | 키 열: A: {a} / B: {b}"

    def _show_compared(self, head: str, extra: str = ""):
        """비교 결과 문구 — 처음 비교 · 키 변경 · 시트 복귀가 같이 쓴다. extra 는 방금 한 일(저장 뒤 다시 비교 등)."""
        counts = self._change_counts()
        key = "" if head.startswith("키:") else self._key_note()     # 앞머리에 이미 키를 적었다
        usage = "  | 셀 선택 후 우클릭 → 병합 준비 → 저장" if any(counts) else ""
        self._show_composed(lambda: head + counts.text() + self._compare_notes(extra, key) + usage)

    def _compare_notes(self, extra: str, key: str = "") -> str:
        """비교 상태바에서 요약 뒤에 붙일 안내 전부. 창이 좁으면 뒤쪽이 잘리므로 덜 급한 것을 뒤에 둔다.
        무엇으로 행을 맞췄는지(key — _key_note)가 다른 모든 수의 전제라 맨 앞이다.
        내용으로 맞춘 짝은 틀릴 수 있고, 기억해 둔 제외 열이 되살아나면 변경이 줄어 보인다."""
        by_content = (f"  | ⚠ 키가 중복되거나 비어 있는 행 {self._dropped}개는 내용 기준으로 비교함"
                      "(열 머리글 우클릭 → 키 열에 추가)" if self._dropped else "")
        header = merge_notes.auto_header_note(self._key_row) if self._key_auto and self._key_row else ""
        return merge_notes.order_notes(key, by_content, self._uncached_label(), extra, self._value_note, header,
                                       self._matched_cols_label(), self._excluded_cols_label(),
                                       self._decode_notes_label(), self._size_note())

    def _matched_cols_label(self) -> str:
        """열을 이름으로 맞췄을 때만 붙는 안내 — 화면 열 번호가 파일과 다르다는 뜻이다.

        말해 주지 않으면 헤더의 열 문자가 왜 A, C, D 처럼 건너뛰는지, 왜 연초록 열이
        생겼는지 알 수 없다.
        """
        cm = self._diff_col_meta
        if not cm or not any(t != (i, i) for i, t in enumerate(cm)):
            return ""
        only_a = sum(1 for a, b in cm if b is None)
        only_b = sum(1 for a, b in cm if a is None)
        tail = ""
        if only_a or only_b:
            parts = []
            if only_a:
                parts.append(f"A에만 있는 열 {only_a}개")
            if only_b:
                parts.append(f"B에만 있는 열 {only_b}개")
            tail = " (" + ", ".join(parts) + ")"
        how = "내용" if isinstance(cm, ContentPairs) else "이름"
        return f"  | 열 {how} 기준 비교{tail}"

    def _decode_notes_label(self) -> str:
        """CSV · JSON 을 읽은 방법 안내(구분자 · 서로 다른 표 항목 · 추정한 인코딩 · 손상된 바이트) — 칸만
        보아서는 모르는 일을 알린다. 두 파일의 이름이 같아 문구도 같으면 한 번만 쓴다."""
        tables = self._raw_data["a"], self._raw_data["b"]
        notes = [delimiter_note(*tables), json_section_note(*tables),
                 *(text_decode_note(p) for p in self._memory_paths())]
        return "".join(f"  | {n}" for n in dict.fromkeys(notes) if n)

    def _uncached_label(self) -> str:
        """계산 결과가 저장되지 않은 수식 안내 — 값으로는 빈 셀이라 차이가 없어 보인다(읽을 때 세어 둔 것)."""
        return merge_notes.uncached_note(
            [(f"{s.upper()} 파일", len(uncached_formulas(p.get_path(), self._current_sheet, scan=False)))
             for s, p in self.panels.items() if p.get_path()])

    def _apply_remembered_key_name(self):
        """기억해 둔 **키 열 이름**이 지금 화면에 있으면 그 자리로 옮긴다.

        번호만 기억하면 열 하나가 끼는 순간 옆 열을 키로 잡는다. 번호는 이름을 못 찾았을 때의 대비책이다
        (_apply_remembered_key 가 이미 적용해 둠). 묶은 키는 이미 찾아 두었고, 자리로 고른 키는 옮기지 않는다."""
        if len(self._key_cols) == 1 and not self._key_pos:
            self._set_key(self._key_row, self._named_col(self._key_cols[0], self._key_mem_name))

    def _named_col(self, now: int, want: str) -> int:
        """이름이 want 인 화면 열 — 없으면 now. 한쪽 파일에만 있는 열은 키가 될 수 없으므로 뺀다. 같은 이름의 열이 여럿이면
        now 가 먼저다 — 다른 자리로 옮기면 새로고침 · 저장마다 키 열이 바뀐다."""
        cm = self._raw_col_match
        names = self._display_header_names(cm) if want else []
        return next((c for c in (now, *range(len(names)))
                     if c < len(names) and names[c] == want and not (cm and None in cm[c])), now)

    def _display_header_names(self, col_meta=None) -> list:
        """화면 열 순서대로의 헤더 이름 — 그 열을 가진 쪽 파일에서 읽는다.

        번호가 아니라 이름으로 기억하려면 '지금 이 화면의 각 열이 무슨 이름인지' 가
        필요하다. 한쪽에만 있는 열은 그쪽 파일에서 읽는다.
        """
        ah, bh = self._header_rows()

        def txt(row, i):
            return row[i] if (i is not None and i < len(row)) else ""

        if not col_meta:
            n = max(len(ah), len(bh))
            return [txt(ah, c) or txt(bh, c) for c in range(n)]
        return [txt(ah, ac) or txt(bh, bc) for ac, bc in col_meta]

    def _header_rows(self, row=None) -> tuple:
        """키 행(헤더 행, row 를 주면 그 행)의 글자 (A, B) — 앞뒤 공백을 뗀다(match_columns 와 같은 규칙)."""
        kr = max((self._key_row if row is None else row) or 0, 0)
        a, b = self._raw_data["a"], self._raw_data["b"]
        return tuple([name_text(v) for v in (d[kr] if kr < len(d) else [])]
                     for d in (a, b))

    def _display_col_ids(self, col_meta=None, width: int = 0) -> list:
        """화면 열마다의 식별자 — 파일별 '검사 제외 열' 기억이 이것으로 열을 찾는다.

          · 이름 있는 열: (이름, 그 이름의 몇 번째) — match_columns 가 짝지을 때 쓰는 바로 그
            식별자(column_tags). 이름만 쓰면 '#' 처럼 같은 이름이 여럿일 때 첫 '#' 를 빼 두어도
            다시 열면 다른 '#' 가 빠졌다 — 그 열의 실제 변경이 숨는다.
          · 이름 없는 열: ("", 화면 열 번호) — 찾을 이름이 없어 자리로 기억한다.

        열을 이름으로 맞춘 화면(col_meta)이면 그 열을 가진 파일의 헤더에서 센다. 공통 열은
        양쪽 식별자가 같고(그래서 짝지어졌다) 한쪽 전용 열끼리는 겹치지 않으므로 화면 안에서
        하나뿐이다. 위치 기준 화면이면 화면 이름 순서대로 센다 — 두 파일 헤더가 어긋나 있어도
        겹치지 않게. width: 위치 기준일 때 헤더보다 넓은 데이터 열도 이름 없는 열로 채운다.
        """
        if col_meta:
            at, bt = (column_tags(h) for h in self._header_rows())
            ids = []
            for c, (ac, bc) in enumerate(col_meta):
                t = (at[ac] if ac is not None and ac < len(at) else
                     bt[bc] if bc is not None and bc < len(bt) else ("", c))
                ids.append(t if t[0] else ("", c))
            return ids
        names = self._display_header_names(None)
        names += [""] * (width - len(names))
        return [t if t[0] else ("", c) for c, t in enumerate(column_tags(names))]

    def _effective_col_meta(self) -> list | None:
        """지금 키로 실제로 쓰일 열 매핑 — 워커에 넘기는 것과 같은 값. 자리로 고른 키면 이름 짝을 쓰지 않는다."""
        return None if self._key_pos else usable_col_meta(self._raw_col_match, one_key(self._key_cols))

    def _remember_excluded(self):
        """지금 검사 제외 열을 **파일+시트별로** 기억한다(A/B 각각).

        어떤 열을 안 볼지는 그 테이블의 성질이지 그때의 기분이 아니다 — 주석 열·현지화
        열은 늘 같은 것을 뺀다. 그런데 제외는 비교할 때마다 초기화돼서, 파일을 열 때마다
        헤더를 우클릭해 같은 열을 다시 골라야 했다. 키를 파일별로 기억하게 만든 것과
        같은 이유다(_remember_key 참조).

        **사용자 조작에서만 부른다.** 키 변경 재계산(_recompute_diff)의 자동 초기화까지
        기록하면, 한 번 키를 건드린 것만으로 애써 잡아 둔 제외가 지워진다.

        열마다 (이름, 그 이름의 몇 번째) 로, 이름 없는 열은 자리로 남긴다(_display_col_ids).
        """
        ids = self._display_col_ids(self._diff_col_meta)
        keep = [ids[c] if c < len(ids) else ("", c) for c in sorted(self._excluded_cols)]
        # 시트별로 — 파일 단위면 한 시트에서 뺀 열 이름이 다른 시트의 같은 이름 열까지 가렸다(검수 실측).
        single = len(self._sheet_names) <= 1
        for path in self._memory_paths():
            save_sheet_excluded2(path, self._current_sheet, keep)
            if single:
                save_last_excluded(path, keep)
            else:
                forget_last_excluded(path)      # _remember_key 와 같은 이유

    def _sheet_excluded_memory(self):
        """지금 시트에 기억한 제외 열 — A 먼저, 없으면 B, 옛 파일 단위 기억은 _legacy_applies 규칙.
        없으면 None([] 는 '전부 해제' 라는 선택)."""
        sheet = self._current_sheet
        paths = self._memory_paths()
        for p in paths:
            mem = load_sheet_excluded2(p, sheet)
            if mem is not None:
                return mem
        for p in paths:
            if not self._legacy_applies(p, "last_sheet_excluded"):
                continue
            mem = load_last_excluded(p)
            if mem is not None:
                save_sheet_excluded2(p, sheet, mem)    # 이 시트의 기억으로 옮긴다(한 번만)
                if len(self._sheet_names) > 1:
                    forget_last_excluded(p)
                return mem
        return None

    def _apply_remembered_excluded(self, ncols: int = 0) -> bool:
        """이 시트에 기억된 제외 열을 적용한다. 하나라도 적용했으면 True.

        A/B 중 먼저 기억이 있는 쪽을 따른다(_apply_remembered_key 와 같은 규칙 —
        보통 같은 이름의 두 빌드라 둘의 기억은 대개 같다).

        기억은 **(헤더 이름, 그 이름의 몇 번째)** 다(_display_col_ids). 번호로 기억하면 열
        하나가 끼는 순간 엉뚱한 열이 회색이 되고, 이름만 기억하면 같은 이름('#' 여럿) 중
        엉뚱한 열이 회색이 된다. 이름 없는 열은 자리로 기억한다 — 그 자리에 지금 이름이
        생겼으면 다른 열이므로 적용하지 않는다(변경을 숨기느니 제외를 버린다).
        옛 설정도 읽는다: 이름만 → 그 이름의 첫째, 숫자 목록 → 화면 열 번호.

        거르는 것 둘:
          · 지금 화면에 없는 열 — 식별자를 못 찾거나 폭을 벗어나면 버린다.
          · 키 열 — 키는 제외할 수 없다(excludable_cols 와 같은 규칙).
        """
        cols = self._remembered_excluded_cols(ncols)
        if cols is None:
            return False
        self._excluded_cols.clear()
        self._excluded_cols.update(cols)
        for p in (self.panel_a, self.panel_b):
            p.table.set_excluded_cols(self._excluded_cols)
        return bool(cols)

    def _remembered_excluded_cols(self, ncols: int = 0) -> set | None:
        """이 시트에 기억된 제외 열의 화면 열 번호(_apply_remembered_excluded 의 규칙). 기억이 없으면 None."""
        meta = self._effective_col_meta()
        ids = self._display_col_ids(meta, ncols)
        where = {ident: c for c, ident in enumerate(ids)}
        width = len(meta) if meta else ncols
        remembered = self._sheet_excluded_memory()
        if remembered is None:              # [] 는 "전부 해제" 라는 선택이다
            return None
        if remembered and all(isinstance(x, int) for x in remembered):
            # 아주 옛 형식 — 화면 열 번호
            cols = [c for c in remembered if not width or c < width]
        else:
            idents = ((x, 0) if isinstance(x, str) else tuple(x) for x in remembered)
            cols = [where[i] for i in idents if i in where]
        return set(staging.excludable_cols(cols, self._key_cols, set()))

    def _on_key_col_changed(self, col: int, side: str = "a"):
        """키를 한 열로 바꾸거나 해제한다(-1). side: 누른 표."""
        self._on_key_cols_changed(key_cols(col), side)

    def _on_key_cols_changed(self, cols, side: str = "a"):
        """키를 cols 로 바꾼다 — 바꾼 뒤의 키 전체, 누른 표(side)의 화면 열. () 는 해제.

        열을 위치로 견주는 화면(행 순서 모드 등)에서 고른 열은 **누른 파일의 열**이다. 이름 짝에서 모두 양쪽에
        있으면 그 짝의 화면 열로 옮겨 이름 기준으로 비교하고, 하나라도 아니면 고른 자리 그대로 비교한다(_key_pos) —
        머리글이 없고 정렬이 바뀐 파일은 이름 짝이 엉뚱해, 이 길이 없으면 키를 정할 수 없다."""
        cols, by_pos = tuple(sorted(set(cols))), False
        if self._refuse_key_change(cols, "열"):
            return
        cm = self._diff_col_meta
        if cols and not cm and self._diff_matrix and self._raw_col_match:
            # 화면 번호를 이름 짝의 번호로 그대로 읽으면 다른 열이 키가 된다(A 의 Lang 을 고르면 Code 가 됐다)
            at = {t["ab".index(side)]: c for c, t in self._both_sided(self._raw_col_match).items()}
            by_pos = any(c not in at for c in cols)
            if not by_pos:
                cols = tuple(sorted(at[c] for c in cols))
        if (cols, by_pos) == (self._key_cols, self._key_pos):
            return
        # 한쪽에만 있는 열은 키가 될 수 없다. 키로 잡으면 반대편에서 키를 읽을 자리가
        # 없어 그 파일의 모든 행이 탈락하므로, 비교 전체가 조용히 위치 기준으로 되돌아
        # 간다(usable_col_meta). 화면이 통째로 달라지는데 이유를 알 수 없게 된다.
        # 묶음에 하나라도 있으면 전부 받지 않는다 — 일부만 골라 쓰면 고르지 않은 키가 된다.
        if cm:
            real = self._both_sided(cm) if len(cols) > 1 else {c: t for c, t in enumerate(cm) if None not in t}
            bad = [c for c in cols if c < len(cm) and c not in real]
        elif by_pos or not self._raw_col_match:        # 열을 위치로 견준다 — 좁은 파일에 없는 자리인지 본다
            bad = [c for c in cols if min(self._widths()) <= c < max(self._widths())]
        else:
            bad = []
        if bad:
            letters = ", ".join(self.panels[side].table._col_letter(c) for c in bad)
            why = ("한쪽 파일에만 있는 열은 키로 설정할 수 없습니다.\n양쪽 파일에 모두 있는 열을 선택하세요."
                   if len(cols) == 1 else
                   f"선택한 열 중 {letters}열은 한쪽 파일에만 있어 키로 설정할 수 없습니다.\n"
                   "양쪽 파일에 모두 있는 열만 선택하세요.")
            QMessageBox.information(
                self, "키 열 설정",
                why + ("\n머리글이 없는 파일이면 키 열을 해제한 후 다시 설정하세요." if cm else ""))
            return
        if not self._key_change_ok():
            return
        self._set_key(self._key_row, cols, by_pos)
        # 전역 기본값은 고치지 않는다 — 고치면 기억이 없는 다른 시트·파일이 이 키로 열려, 시트별로
        # 기억하는 뜻이 사라진다(검수 실측: Item 시트의 ItemID 키가 Reward 시트로 번짐).
        self._remember_key()                           # 이 파일의 이 시트엔 이 키를 기억
        if self._raw_data["a"] or self._raw_data["b"]:
            self._recompute_diff()

    def _refuse_key_change(self, cols: tuple, what: str) -> bool:
        """저장이나 비교가 끝나기 전에 키를 cols 로 바꾸려 하면 받지 않고 알린다 → 받지 않았으면 True.

        저장 중에 고른 키는 저장이 끝나면 사라질 머리글로 기억된다. 파일을 읽는 중에는 화면에 남은 앞 표의 열 번호가 새
        파일의 다른 열일 수 있다. 묶은 키는 다시 비교하는 중에도 화면과 _key_cols 의 번호가 서로 다른 기준(위치 · 이름
        짝)일 수 있어 받지 않는다. 한 열끼리의 연속 변경은 마지막 것만 남으므로 받는다."""
        if self._refuse_if_saving():
            self._show_key()
            return True
        multi = len(cols) > 1 or len(self._key_cols) > 1
        if not cols or (self._diff_matrix and (not multi or self._shown_token == self._diff_token)):
            return False
        if not multi and not any(p.table.model().rowCount() for p in (self.panel_a, self.panel_b)):
            return False                       # 화면에 앞 표가 없다
        if len(self._memory_paths()) > 1:
            self.status.showMessage(f"비교가 완료된 후 키 {what}을 변경하세요.")
            return True
        # 파일이 하나뿐인 미리보기 — 기다릴 비교가 없다. 한 열로 바꾸는 것은 받지만, 키 행만 바꾸면 묶은 키의 기억을 이
        # 화면에 없는 이름으로 덮게 된다.
        if not multi or (what == "열" and len(cols) < 2):
            return False
        self.status.showMessage(f"두 파일을 비교할 때 키 {what}을 변경할 수 있습니다.")
        return True

    def _on_key_row_changed(self, row: int):
        if row == self._key_row or self._refuse_key_change(self._key_cols, "행"):
            return
        # 열 매칭은 헤더 행 이름으로 하므로 키 행이 바뀌면 다시 맞춘다 — 예전엔 옛 헤더 행 기준
        # 매칭이 남아 같은 열이 'A 전용 + B 전용' 두 열로 갈라졌다(F5 해야 맞았다, 검수 실측).
        cols, match = self._key_cols, self._raw_col_match
        if self._raw_data["a"] or self._raw_data["b"]:
            match = match_columns(self._raw_data["a"], self._raw_data["b"], row)
            if not self._key_pos:                      # 자리로 고른 키는 번호가 곧 파일 열이다
                cols = self._followed_keys(self._raw_col_match, match)
                if len(self._key_cols) > 1 and not set(cols or ()) <= self._both_sided(match).keys():
                    cols = None
            if cols is None:                           # 준비를 버릴지 묻기 전에 — 어차피 바꾸지 않는다
                self._show_key()
                QMessageBox.information(
                    self, "키 행 설정",
                    "선택한 행을 키 행으로 설정하면 키 열 중 일부가 한쪽 파일에만 있는 열이 됩니다.\n"
                    "키 열을 해제한 후 키 행을 설정하세요.")
                return
        if not self._key_change_ok():
            return
        self._raw_col_match = match
        self._set_key(row, cols, self._key_pos)
        self._remember_key()                           # 이 파일의 이 시트엔 이 키를 기억
        if self._raw_data["a"] or self._raw_data["b"]:
            self._recompute_diff()

    def _key_change_ok(self) -> bool:
        """키를 바꾸면 이 시트의 준비가 풀린다(같은 칸 좌표가 다른 칸이 된다) — 있으면 먼저 묻는다
        (검수 keys_columns-06). 아니요면 표의 키 표시를 되돌린다."""
        was = self._diff_token, getattr(self, "_compare_gen", 0), self._current_sheet
        if self._confirm_discard(len(self._staged)):
            if was == (self._diff_token, getattr(self, "_compare_gen", 0), self._current_sheet):
                return True
            # 묻는 동안 다시 읽었다 — 고른 열 번호는 앞 표의 것이라 새 표에서는 다른 열일 수 있다
            self._show_key()
            self.status.showMessage("확인하는 동안 화면이 갱신되어 키를 변경하지 않았습니다. 다시 선택하세요.")
            return False
        self._show_key()
        self.status.showMessage("키 변경이 취소되었습니다. 병합 준비가 유지됩니다.")
        return False

    def _followed_keys(self, old_cm, new_cm) -> tuple | None:
        """열 매칭이 바뀐 뒤에도 **같은 파일 열**인 키 열(화면 열 번호는 매칭에 따라 바뀐다).
        옛 화면 열의 (A 열, B 열)을 새 매칭에서 찾는다 — 둘 다 같은 열, 없으면 A 열, 없으면 B 열.
        키가 한 열이면 못 찾아도 지금 번호를 그대로 둔다. 묶은 키는 하나라도 못 찾거나, 한쪽 파일에만 있게 되거나,
        두 키가 한 열로 모이면 None — 일부 열만 남은 키나 위치 기준 비교로 조용히 바뀌지 않게."""
        out = []
        for kc in self._key_cols:
            want = a_col = b_col = None
            if not old_cm:
                a_col = b_col = kc
            elif kc < len(old_cm):
                a_col, b_col = old_cm[kc]
            if new_cm:
                want = next((c for c, t in enumerate(new_cm) if t == (a_col, b_col)), None)
                if want is None and a_col is not None:
                    want = next((c for c, t in enumerate(new_cm) if t[0] == a_col), None)
                if want is None and b_col is not None:
                    want = next((c for c, t in enumerate(new_cm) if t[1] == b_col), None)
            else:
                want = a_col if a_col is not None else b_col
            if len(self._key_cols) == 1:
                return self._key_cols if want is None else (want,)
            one_sided = None in new_cm[want] if new_cm and want is not None else a_col != b_col
            if want is None or want in out or one_sided:
                return None
            out.append(want)
        return tuple(sorted(out))

    def _recompute_diff(self):
        self._merged_cells.clear()   # 제자리 비우기 — 선언부 주석 참조
        self._staged.clear()         # 〃
        # 키가 바뀌면 같은 (r, c) 가 다른 셀을 뜻한다 — 취소 스택 · 이동 위치도 무효.
        self._undo_stack.clear()
        self._nav_pos = None
        # 키 열이 바뀌면 동일 인덱스가 다른 의미가 될 수 있으므로 제외 상태도 리셋.
        self._excluded_cols.clear()
        self.panel_a.table.set_excluded_cols(self._excluded_cols)
        self.panel_b.table.set_excluded_cols(self._excluded_cols)
        # 키 열 변경 시 사용자의 현재 토글 상태(diff_only_btn)는 그대로 유지한다.
        # 재계산도 DiffWorker(백그라운드)로 — 키 변경 시 프리즈 제거. 결과는 _on_diff_ready.
        self._set_buttons_enabled(False)
        self._start_diff("recompute")

    # ── 변경 행 필터 ──────────────────────────────────────────────────────────

    def _toggle_diff_only_shortcut(self):
        if self.diff_only_btn.isEnabled():
            self.diff_only_btn.setChecked(not self.diff_only_btn.isChecked())

    def _on_diff_only_toggled(self, checked: bool):
        self._diff_only = checked
        self._apply_diff_filter()

    # ── 수식 포함 ─────────────────────────────────────────────────────────────

    def _with_formulas(self) -> bool:
        """'수식 포함' 이 지금 유효한가 — 켜져 있고 두 파일에서 수식을 읽고 쓸 수 있다. 버튼을 직접 보지 말고 이것만 읽는다.
        지금 시트를 읽는 동안에도 떠나 둔 시트의 준비를 저장하므로, 지금 시트의 비교 결과가 있는지는 보지 않는다."""
        return self.formula_btn.isChecked() and self._formula_formats()

    def _formula_formats(self) -> bool:
        return all(os.path.splitext(p.get_path())[1].lower() in SAVABLE_EXTS for p in self.panels.values())

    def _on_formula_toggled(self, on: bool):
        if getattr(self, "_save_in_flight", False) or self._saving_now():
            # 저장은 누른 순간의 상태로 끝까지 간다 — 여기서 준비를 풀면 화면과 파일이 달라진다
            blocked = self.formula_btn.blockSignals(True)
            self.formula_btn.setChecked(not on)
            self.formula_btn.blockSignals(blocked)
            self._refuse_if_saving()
            return
        released = 0 if on else self._release_formula_cells()
        self._apply_diff_filter()

        def compose():
            text = "수식 포함: " + ("켜짐" + self._formula_hint() if on else "꺼짐")
            if released:
                text += f"  | 수식만 다른 셀의 병합 준비 {released}개 해제됨"
            return text + (f"  | 병합 준비: 셀 {len(self._staged)}개{self._staged_notes()}" if self._staged else "")
        self._show_composed(compose)

    def _formula_hint(self) -> str:
        """켰을 때 새로 할 수 있는 것 — 확인이 늦게 끝나면 고쳐 적는다(_redraw_status)."""
        if self._notes is None:
            return "  | 수식 차이를 확인하는 중입니다." if self._notes_worker is not None else ""
        if self._notes.skipped:
            return "  | 시트가 커서 값은 같고 수식이 다른 셀은 병합할 수 없습니다."
        merged = sum(rc in self._merged_cells for rc in self._plain_formulas())
        return ((f"  | 병합할 수 있는 수식 차이: 셀 {len(self._formula_only):,}개" if self._formula_only else "")
                + (f"  | 이미 병합한 셀 {merged:,}개의 수식은 새로고침(F5)한 후 병합할 수 있습니다." if merged else ""))

    def _plain_formulas(self) -> list:
        """값은 같고 수식이 다르며, 적어도 한 파일의 수식을 병합할 수 있는 셀들."""
        return [rc for rc, n in self._notes.cells.items()
                if value_notes.plain_formula(n, 0) or value_notes.plain_formula(n, 1)]

    def _takes_formula(self, rc: tuple, direction: str) -> bool:
        """이 방향으로 가져올 수식이 있나 — 가져올 쪽이 상수면 받는 파일의 수식만 사라진다."""
        note = self._notes.cells.get(rc) if self._notes is not None else None
        return note is not None and value_notes.plain_formula(note, int(direction != DIR_A2B))

    def _is_same(self, rc: tuple) -> bool:
        return self._diff_matrix[rc[0]][rc[1]][0] == STATUS_SAME

    def _sync_value_notes(self):
        super()._sync_value_notes()
        on = self._notes is not None and self._with_formulas()
        self._formula_only = frozenset(self._plain_formulas()) - self._merged_cells if on else frozenset()
        self._formula_notes = {rc: n for rc, n in self._shown_notes.items() if rc in self._formula_only}
        for t in self._nav_tables():
            t.model().set_formula_only(self._formula_only)

    def _note_rows(self) -> set:
        """수식 차이를 확인하기 전에 되살린 준비(_apply_post_save_carry)도 숨긴 채 저장하지 않는다."""
        rows = super()._note_rows()
        if self._with_formulas():
            rows |= {r for r, c in self._staged if c not in self._excluded_cols and self._is_same((r, c))}
        return rows

    def _release_formula_cells(self) -> int:
        """값이 같은 셀의 준비를 모든 시트에서 푼다 → 푼 수. 하나라도 남으면 꺼진 저장이 받는 파일의 수식을 값으로 바꾼다."""
        cells = {rc for rc in self._staged if self._is_same(rc)}
        for rc in cells:
            for held in (self._staged, self.panel_a._staged_display, self.panel_b._staged_display):
                held.pop(rc, None)
        self._undo_stack[:] = _without_same(self._diff_matrix, self._undo_stack)
        self._notify_cells(cells)
        n = len(cells)
        for snap in self._sheet_cache.values():
            gone = [(r, c) for r, c in snap["staged"] if snap["matrix"][r][c][0] == STATUS_SAME]
            n += len(gone)
            for held in (snap["staged"], *snap["display"]):
                for rc in gone:
                    held.pop(rc, None)
            snap["undo"] = _without_same(snap["matrix"], snap["undo"])
        for carry in (*self._sheet_carry.values(), self._post_save_carry):
            if carry is not None:
                left = [x for x in carry["staged"] if x[0] not in carry["formulas"]]
                n += len(carry["staged"]) - len(left)
                carry["staged"] = left
        self._set_save_btn_state()
        return n

    def _formula_refusal(self, cells: set, direction: str) -> str:
        """고른 셀을 하나도 병합할 수 없는 까닭이 수식에 있으면 그 안내, 아니면 ''."""
        if not cells or not self._with_formulas():
            return ""
        if self._notes is None:
            return ("수식 차이를 확인하고 있습니다. 완료된 후 다시 시도하세요." if self._notes_worker is not None
                    else "수식 차이를 확인하지 못했습니다. 새로고침(F5)하세요.")
        if self._notes.skipped:
            return "시트가 커서 값은 같고 수식이 다른 셀은 병합할 수 없습니다."
        if cells & self._formula_only:
            return f"{'A' if direction == DIR_A2B else 'B'} 파일의 셀에 병합할 수 있는 수식이 없습니다."
        noted = [rc for rc in cells if getattr(self._notes.cells.get(rc), "kind", "") == value_notes.FORMULA]
        if any(rc in self._merged_cells for rc in noted):
            return "이미 병합한 셀입니다. 수식을 병합하려면 새로고침(F5)하세요."
        return "값이 같은 셀의 배열 수식과 데이터 표는 병합할 수 없습니다." if noted else ""

    def _explain_ignored(self, direction: str):
        """병합할 것이 없는 셀에서 Alt+← · Alt+→ 를 눌렀다 — 수식 때문이면 까닭을 알린다."""
        if self._diff_matrix and self._shown_token == self._diff_token:
            cells = self.panel_a.table.get_selected_cells() | self.panel_b.table.get_selected_cells()
            text = self._formula_refusal(cells - self._staged.keys(), direction)
            if text:
                self.status.showMessage(text)

    # ── 변경 행 숨기기 ────────────────────────────────────────────────────────

    def _apply_diff_filter(self):
        # 숨김 행이 바뀌면 찾기 결과 목록도 달라진다 — 캐시를 버린다.
        self._invalidate_find_cache()
        self._drop_stops()
        if not self._diff_matrix:
            self._update_minimap()
            self._refresh_freeze()
            return
        self._note_sheet_count()
        self._sync_value_notes()
        # 목표 숨김 집합(desired)을 계산하고, 각 행의 '실제' 뷰 숨김 상태와 다를 때만
        # setRowHidden을 호출한다. 캐시(과거 _hidden_rows) 대신 isRowHidden으로 실제
        # 상태를 조회하므로, 모델 리셋이 숨김 상태를 초기화하는 플랫폼(실 Windows)에서도
        # 항상 정확하다. 키 열 변경으로 매트릭스가 재계산돼도 어긋나지 않음.
        excl = self._excluded_cols
        # 틀 고정: 고정 행(0..key_row)은 본체에서 숨긴다 — 상단 고정 띠(top/corner)에 항상 표시되므로
        # 본체에 중복 렌더하지 않고, 스크롤 영역이 고정 띠 밑으로 가려지는 것도 방지한다.
        desired = set(range(min(self._key_row + 1, len(self._diff_matrix))))
        if self._diff_only:
            # 병합됨(연파랑) 셀이 있는 행은 값이 같아졌어도 계속 표시 —
            # 저장 직후 행이 사라져 병합 결과를 확인할 수 없던 문제 방지.
            # (새 비교/새로고침으로 _merged_cells가 리셋되면 일반 규칙으로 복귀)
            shown_rows = {r for (r, c) in self._merged_cells if c not in excl} | self._note_rows()
            # 행별 변경열 마스크로 판정 — 행마다 O(C) 튜플 언패킹을 돌던 것을
            # 정수 AND 하나로 줄인다(6328행 x 71열: 66ms -> 0.5ms).
            masks = self._row_masks_checked()
            keep = self._keep_mask()
            for r in range(len(self._diff_matrix)):
                if r <= self._key_row:   # 고정 행 — 이미 desired에 포함(본체 숨김)
                    continue
                if r in shown_rows:
                    continue
                if not (masks[r] & keep):
                    desired.add(r)
        # 실제로 숨김이 뒤집힌 행만 틀 고정 오버레이에 미러하도록 side 별로 모은다 —
        # 열 제외처럼 행 가시성이 그대로인 갱신에서 오버레이 미러 비용이 0 이 된다.
        # 루프가 행을 오름차순으로 돌므로 append 만으로 정렬된 리스트가 된다
        # (set 으로 모으면 해싱 비용이 들고, 미러가 뒤죽박죽 순서로 돌아 더 느려진다).
        flipped: dict[str, list] = {}
        for side, tbl in (("a", self.panel_a.table), ("b", self.panel_b.table)):
            changed: list[int] = []
            flipped[side] = changed
            # setRowHidden은 sectionResized(_, _, 0)을 emit해 _user_row_heights를
            # 오염시킨다. _applying_sizes 플래그로 _on_section_v_resized 기록을 차단.
            tbl._applying_sizes = True
            prev_upd = tbl.updatesEnabled()
            tbl.setUpdatesEnabled(False)   # 대량 setRowHidden 중 재도색 방지(40k행 성능)
            # ScrollPerItem에선 setRowHidden 하나마다 per-item 스크롤 범위 재계산이 일어나
            # 대량 숨김(수만 행)이 ~O(R²)로 폭주한다. 루프 동안 ScrollPerPixel로 바꿨다가
            # 복원하면 O(R)로 떨어진다(복원 시 1회만 재계산).
            prev_vmode = tbl.verticalScrollMode()
            tbl.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
            try:
                nrows = tbl.rowCount()
                for r in range(nrows):
                    want = r in desired   # 여분(EXTRA) 행은 desired에 없으므로 항상 표시
                    if tbl.isRowHidden(r) != want:
                        tbl.setRowHidden(r, want)
                        changed.append(r)
            finally:
                tbl.setVerticalScrollMode(prev_vmode)
                tbl._applying_sizes = False
                tbl.setUpdatesEnabled(prev_upd)
        self._update_minimap()
        self._refresh_freeze(flipped)

    def _refresh_freeze(self, changed_rows: dict | None = None):
        """양 패널 틀 고정 오버레이 갱신(앵커·크기·숨김행·스크롤·지오메트리 재적용).

        changed_rows: {side: 이번에 숨김이 뒤집힌 행 집합}. 주면 좌측 오버레이의 행
        미러를 그 행들로 한정한다. None 이면 전 행 스캔(구조가 바뀐 경로).
        오버레이가 본체와 동기라는 보장이 없을 때는 FreezeController 쪽에서 델타를
        무시하고 전 행을 훑으므로, 여기서는 힌트만 넘기면 된다.
        """
        for side, fc in getattr(self, "_freeze", {}).items():
            fc.refresh(None if changed_rows is None
                       else changed_rows.get(side, ()))

    def _clear_freeze(self):
        for fc in getattr(self, "_freeze", {}).values():
            fc.clear()

    def _clear_row_filter(self):
        """숨김 행을 전부 해제 — 미리보기 전환 등 diff 모드를 떠날 때 호출.
        QTableView는 리셋 후에도 숨김을 기억할 수 있어 명시적으로 풀어야 한다."""
        for tbl in (self.panel_a.table, self.panel_b.table):
            tbl._applying_sizes = True
            prev_vmode = tbl.verticalScrollMode()
            tbl.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)   # 대량 unhide O(R²) 방지
            try:
                for r in range(tbl.rowCount()):
                    if tbl.isRowHidden(r):
                        tbl.setRowHidden(r, False)
            finally:
                tbl.setVerticalScrollMode(prev_vmode)
                tbl._applying_sizes = False

    # ── 변경 셀 탐색(이전/다음) ───────────────────────────────────────────────

    def _on_prev_diff_shortcut(self):
        if self.prev_diff_btn.isEnabled():
            self._goto_changed(-1)

    def _on_next_diff_shortcut(self):
        if self.next_diff_btn.isEnabled():
            self._goto_changed(+1)

    _BASE_FILE = 0      # A(원본)에 없으면 새 행 · 열, B 에 없으면 삭제
    _FILE_NAMES = ("A", "B")

    def _notes_files(self) -> tuple:
        return self._compared_paths, self._compared_stats

    def _nav_tables(self) -> tuple:
        return (self.panel_a.table, self.panel_b.table)

    def _nav_data(self) -> tuple:
        return (self._diff_matrix, self._row_masks_checked(), None, self._diff_row_meta or [],
                self._diff_col_meta, (self._raw_data["a"], self._raw_data["b"]))

    def _goto_changed(self, direction: int):
        """direction=+1: 다음 변경 셀, -1: 이전 변경 셀."""
        if self._diff_matrix:
            self._goto_change(direction)

    def _focus_grid(self):
        """비교가 끝나면 키보드 포커스를 A 표로 넘긴다.

        비교는 대개 경로칸에서 Enter 를 눌러 시작하므로, 끝난 뒤에도 포커스가 경로칸에
        남는다. 그러면 PageUp/PageDown·방향키가 표에 닿지 않아 **셀을 한 번 클릭하기
        전에는 스크롤조차 되지 않는다**(실측: 비교 직후 포커스=경로칸, PageDown 을 눌러도
        스크롤값 0 그대로).
        단, 사용자가 방금 글자를 치거나 고르고 있을 수 있는 칸(찾기 입력란·셀값란, 새 경로를 적는 경로칸)에서는
        포커스를 뺏지 않는다 — 비교는 비동기라 그 사이 사용자가 옮겨 갔을 수 있다. 다른 프로그램이 앞에 있으면
        QApplication.focusWidget() 이 None 이므로 이 탭이 기억하는 칸으로 가른다.
        뒤에 있는 탭이면 앞으로 올 때까지 미룬다 — 숨은 표도 setFocus 를 받아, 앞 탭에서 치던 글자가 사라진다.
        """
        self._focus_when_shown = False
        fw = self.focusWidget()
        if fw is not None:
            protected = (self.find_edit, self.panel_a.cell_edit, self.panel_b.cell_edit)
            if any(w is fw or w.isAncestorOf(fw) for w in protected):
                return
            for p in self.panels.values():
                if fw is p.path_edit and p.typed_path() != p.get_path():
                    return
        self._focus_when_shown = self.isHidden()
        if not self._focus_when_shown:
            self.panel_a.table.setFocus()

    # ── 찾기 ──
    def _focus_find(self):
        """Ctrl+F — 찾기 입력란 포커스 + 전체 선택."""
        if self.find_edit.isEnabled():
            self.find_edit.setFocus()
            self.find_edit.selectAll()

    def _make_find_matcher(self, term: str):
        """검색 옵션(대소문자 무시/전체 단어)에 맞는 판별 함수를 반환."""
        return make_find_matcher(term, self.find_case_btn.isChecked(),
                                 self.find_word_btn.isChecked())

    def _iter_find_matches(self, match):
        """검색어와 일치하는 (r, c) 셀을 행 우선 순서로 yield.
        diff 모드: 숨겨진 행/제외 열 제외(고정 행은 띠에 보이므로 포함), A/B 표시 텍스트 중 한쪽이라도 일치하면 매치.
        미리보기 모드(파일 1개만 로드)에서도 로드된 패널의 데이터를 검색한다.

        diff 모드는 _diff_matrix 튜플을 직접 읽는다(_iter_find_matches_diff) —
        셀당 모델 display_text() 를 양쪽에 호출하면 449K셀 표에서 파이썬 메서드
        호출이 90만 회가 되어 F3 한 번에 640ms 가 들었다(직접 읽기 93ms, 6.8배).
        """
        if self._diff_matrix:
            yield from self._iter_find_matches_diff(match)
            return
        # 미리보기 모드 — _diff_matrix 가 없어 모델 표시 텍스트로 검색한다.
        models = (self.panel_a.table.model(), self.panel_b.table.model())
        rows = max(m.data_rows for m in models)
        cols = max(m.data_cols for m in models)
        for r in range(rows):
            for c in range(cols):
                for model in models:
                    if match(model.display_text(r, c)):
                        yield (r, c)
                        break

    def _iter_find_matches_diff(self, match):
        """diff 모드 찾기 스캔 — _diff_matrix 를 직접 읽는 빠른 경로.

        판정 대상은 **화면에 보이는 텍스트**여야 한다. 병합 준비된 셀은 display_text 가
        양쪽 패널에 staged 방향의 값 하나만 주므로, 그 셀만 해당 값으로 판정한다.
        이 우회를 빼고 (a_val, b_val) 를 늘 둘 다 보면, 화면에 없는 쪽 값에 일치해
        '보이지 않는 글자를 찾는' 오동작이 된다.
        """
        dm = self._diff_matrix
        excl = self._excluded_cols
        staged = self._staged
        hidden, frozen = self.panel_a.table.isRowHidden, self.panel_a.table.frozen_rows()
        cols = len(dm[0])
        for r in range(len(dm)):
            if r >= frozen and hidden(r):
                continue
            row = dm[r]
            for c in range(cols):
                if c in excl:
                    continue
                cell = row[c]
                if staged:   # 보통 비어 있음 — 빈 경우 셀당 falsy 검사 1회로 끝난다
                    direction = staged.get((r, c))
                    if direction is not None:
                        if match(cell[1] if direction == DIR_A2B else cell[2]):
                            yield (r, c)
                        continue
                if match(cell[1]) or match(cell[2]):
                    yield (r, c)

    def _invalidate_find_cache(self):
        """찾기 결과 캐시 버리기 — 표가 다시 만들어지거나 행 가시성이 바뀔 때."""
        self._find_cache = None

    def _find_cells(self, term: str) -> list:
        """검색어에 맞는 셀 목록 — 같은 조건으로 다시 물으면 스캔을 건너뛴다.

        F3 는 누를 때마다 표 전체를 다시 훑었다(실측: 449,288셀 · '변경점만 보기' OFF
        에서 한 번에 113~299 ms, 중앙값 138 ms. 필터 ON 은 숨은 행을 건너뛰어 0.6 ms).
        결과는 **검색어·검색 옵션·표·필터 상태·제외 열·병합 준비 상태**가 그대로면 바뀌지
        않으므로, 그 조합을 열쇠로 캐시한다. 표 자체는 identity 로 대조하고(새 비교·시트
        전환이면 다른 객체), 행 가시성이 바뀌는 경로는 _invalidate_find_cache 로 버린다.

        미리보기(파일 1개) 모드는 캐시하지 않는다 — 스캔이 _diff_matrix 가 아니라 모델
        표시 텍스트를 읽어, 무엇이 바뀌면 결과가 달라지는지 열쇠로 표현할 수 없다.
        """
        matcher = self._make_find_matcher(term)
        if not self._diff_matrix:
            return list(self._iter_find_matches(matcher))
        key = (term, self.find_case_btn.isChecked(), self.find_word_btn.isChecked(),
               self._diff_only, tuple(sorted(self._excluded_cols)),
               len(self._staged),
               hash(frozenset(self._staged.items())) if self._staged else 0)
        hit = self._find_cache
        if hit is not None and hit[0] == key and hit[1] is self._diff_matrix:
            return hit[2]
        cells = list(self._iter_find_matches(matcher))
        self._find_cache = (key, self._diff_matrix, cells)
        return cells

    def _goto_find(self, direction: int):
        """direction=+1: 다음 찾기, -1: 이전 찾기. 끝에 도달하면 반대편에서 순환.
        diff 모드뿐 아니라 미리보기(파일 1개) 상태에서도 동작한다."""
        term = self.find_edit.text()
        has_data = (self.panel_a.table.model().data_rows
                    or self.panel_b.table.model().data_rows)
        if not term or not has_data:
            return
        cells = self._find_cells(term)
        if not cells:
            self.status.showMessage(f'"{term}"과(와) 일치하는 항목이 없습니다.')
            return
        anchor = self._current_anchor()
        wrapped = ""
        if direction > 0:
            target = next((p for p in cells if p > anchor), None)
            if target is None:
                target = cells[0]
                wrapped = "  | 처음부터 다시 검색함"
        else:
            target = next((p for p in reversed(cells) if p < anchor), None)
            if target is None:
                target = cells[-1]
                wrapped = "  | 끝에서부터 다시 검색함"
        self._land_on(*target)
        idx = cells.index(target) + 1
        self.status.showMessage(f'찾기: "{term}" {idx}/{len(cells)}개 일치{wrapped}')

    def _update_minimap(self):
        """현재 표시 중인 행을 기준으로 변경 행/열의 비율 위치를 양쪽
        세로/가로 스크롤바에 전달한다.
        - 세로: 가시 행 중 변경 셀이 하나라도 있는 행의 위치.
        - 가로: 가시 행 안에서 변경 셀이 있는 열의 위치.
        """
        row_ratios = []
        col_ratios = []
        if self._diff_matrix:
            # 행 마스크 한 번 훑어 세로 비율과 '변경 열 합집합'을 동시에 모은다 —
            # 예전엔 행마다 O(C), 열마다 O(R) 을 따로 돌아 O(R x C) 를 두 번 갔다
            # (6328행 x 71열: 122ms -> 1.3ms).
            masks = self._row_masks_checked()
            keep = self._keep_mask()
            is_hidden = self.panel_a.table.isRowHidden
            visible_rows = [r for r in range(len(self._diff_matrix))
                            if not is_hidden(r)]
            n = len(visible_rows)
            denom = n - 1
            colmask = 0
            for vi, r in enumerate(visible_rows):
                m = masks[r] & keep
                if m:
                    colmask |= m
                    row_ratios.append(0.0 if n == 1 else vi / denom)

            cols_total = len(self._diff_matrix[0])
            if cols_total == 1:
                if colmask & 1:
                    col_ratios.append(0.0)
            elif cols_total > 1:
                denom_c = cols_total - 1
                c = 0
                while colmask:
                    if colmask & 1:
                        col_ratios.append(c / denom_c)
                    colmask >>= 1
                    c += 1
        for tbl in (self.panel_a.table, self.panel_b.table):
            v = tbl.verticalScrollBar()
            if isinstance(v, MinimapScrollBar):
                v.set_change_ratios(row_ratios)
            h = tbl.horizontalScrollBar()
            if isinstance(h, MinimapScrollBar):
                h.set_change_ratios(col_ratios)

    # ── 선택 셀 스테이징 (우클릭) ─────────────────────────────────────────────

    def _unmergeable_cells(self, cells, direction: str) -> set:
        """병합할 수 없는 셀 — 한쪽 파일에만 있는 열. 판정은 **행마다** 다르다.

        · 대상에 그 열이 없으면 쓸 자리가 없다(열 삽입 미지원).
        · 소스에 그 열이 없으면 쓸 값이 "" 라 대상의 멀쩡한 열을 비우게 된다. 열 하나를
          통째로 지우는 셈이라 손대지 않는다 — 헤더가 연초록이라 눈에 보인다.
        · ★ 단, 그 **행이 대상에만 있으면** 이 병합은 곧 '행 삭제' 다. 그때는 한쪽 전용
          열까지 비워야 행이 통째로 비고 삭제로 승격된다. 여기서 빼면 그 열만 값이 남아
          반쪽짜리 빈 행이 생긴다(build_side_patches 에 같은 규칙이 있다).
        """
        cm = self._diff_col_meta
        if not cm:
            return set()
        a2b = (direction == DIR_A2B)
        meta = self._diff_row_meta or []
        out = set()
        for (r, c) in cells:
            if not (0 <= c < len(cm)):
                continue
            a_col, b_col = cm[c]
            tgt_col = b_col if a2b else a_col
            src_col = a_col if a2b else b_col
            if tgt_col is None:
                out.add((r, c))
                continue
            if src_col is None:
                a_row, b_row = meta[r] if r < len(meta) else (None, None)
                src_row = a_row if a2b else b_row
                if src_row is not None:      # 행이 양쪽에 있다 → 그 열은 손대지 않는다
                    out.add((r, c))
        return out

    def _json_extra_cells(self, cells, direction: str) -> set:
        """보내는 파일이 JSON 일 때 표에 속하지 않는 항목의 칸 — 표 아래에 붙인 경로 행과 그 값을 두는 열.
        레코드가 아니라서 받는 표에 넣으면 경로가 키로 적힌 행이나 '(표 밖의 값)' 이라는 머리글이 생긴다."""
        i = 0 if direction == DIR_A2B else 1
        src = self._raw_data["ab"[i]]
        extra = getattr(src, "extra_rows", 0)
        if not extra:
            return set()
        first, meta, cm = len(src) - extra, self._diff_row_meta or [], self._diff_col_meta
        last = len(src[0]) - 1
        return {(r, c) for (r, c) in cells       # JSON 에 없는 행은 두 경우가 아니다(행 삭제)
                if r < len(meta) and meta[r][i] is not None
                and (meta[r][i] >= first or (cm[c][i] if cm and c < len(cm) else c) == last)}

    def _target_lacks_sheet(self, direction: str) -> str:
        """direction 으로 받는 파일에 지금 시트가 없으면 그 파일 이름('A'/'B'), 있으면 ''.
        시트 목록을 모르는 파일(CSV·JSON·읽기 실패)은 막지 않는다."""
        sheet = self._current_sheet
        if not sheet:
            return ""
        side, panel = (("B", self.panel_b) if direction == DIR_A2B else ("A", self.panel_a))
        path = panel.get_path()
        names = list_sheet_names(path) if path else []
        return side if names and sheet not in names else ""

    def _notes_of(self, jobs, with_formulas: bool = False) -> str:
        """이대로 저장하면 덮이는 수식·빈칸, 시트 끝에 붙는 새 행 — jobs = [(매트릭스, 행 메타, 열 메타,
        준비, 수식 플래그, 시트)]. 방향마다 받는 파일이 달라 따로 세어 합친다. 플래그를 아직 못 읽은 파일의
        수식은 세지 않는다(0 이라고 말하지도 않는다). 배열 수식의 범위는 비교할 때 읽어 둔 것을 쓴다.
        with_formulas = '수식 포함' 저장 — 수식째 들어가는 칸은 덮이는 것으로 세지 않는다."""
        formulas, blanks, errors, tail = None, 0, 0, 0
        lost, heads, rest = (), 0, 0
        for matrix, row_meta, col_meta, staged, flags, sheet in jobs:
            dirs = set(staged.values())
            for side, direction in (("a", DIR_B2A), ("b", DIR_A2B)):
                if direction not in dirs:
                    continue
                layout, other = merge_notes.layout2(direction), "b" if side == "a" else "a"
                # 가져올 칸이 수식인지 모르면 덮이는 수식도 셀 수 없다
                known = not with_formulas or flags[other] is not None
                eff = merge_notes.merge_effects(matrix, row_meta, col_meta, staged, layout,
                                                flags[side] if known else None, {direction: flags[other]},
                                                with_formulas)
                if eff.formulas is not None:
                    formulas = (formulas or 0) + eff.formulas
                blanks += eff.blanks
                errors += eff.errors
                tail += merge_notes.misplaced_new_rows(row_meta, staged, layout)
                arrays, theirs = (array_ranges(self.panels[s].get_path(), sheet, scan=False) for s in (side, other))
                if with_formulas:
                    arrays = merge_notes.unlike_arrays(row_meta, col_meta, staged, layout, arrays, {direction: theirs})
                arr = merge_notes.array_effects(matrix, row_meta, col_meta, staged, layout, arrays)
                lost, heads, rest = lost + arr.lost, heads + arr.heads, rest + arr.rest
        return " · ".join(t for t in (
            merge_notes.effects_text(merge_notes.Effects(formulas, blanks, errors)),
            merge_notes.array_text(merge_notes.ArrayEffects(lost, heads, rest)),
            merge_notes.tail_rows_text(tail)) if t)

    def _show_staged(self, head: str, tail: str = ""):
        """준비 칸 수를 말하는 상태바 문구 — 지금 준비 전체가 덮는 것을 함께 적는다."""
        self._show_composed(lambda: head + self._staged_notes() + tail)

    def _staged_notes(self) -> str:
        """지금 시트의 준비를 저장하면 — 수식째 들어가는 수(예상)와 덮이는 것."""
        flags, on = self._formula_flags, self._with_formulas()
        notes = self._notes_of([(self._diff_matrix, self._diff_row_meta, self._diff_col_meta, self._staged,
                                 flags, self._current_sheet)], on)
        counts = [merge_notes.formula_cells(
            self._diff_matrix, self._diff_row_meta, self._diff_col_meta, self._staged, merge_notes.layout2(d),
            {d: flags["a" if d == DIR_A2B else "b"]}) for d in set(self._staged.values())] if on else []
        formulas = "" if None in counts else merge_notes.formulas_text(sum(counts))
        return (f"  | {formulas}" if formulas else "") + (f"  | ⚠ {notes}" if notes else "")

    def _refuse_if_saving(self) -> bool:
        """저장이 도는 동안엔 준비를 바꾸지 않는다 — 저장은 시작할 때의 준비로 쓰는데, 그 사이 Ctrl+Z 가
        '준비 취소' 라고 말한 칸이 파일에는 그대로 저장됐다(검수 merge_save-08). 3파일과 같은 규칙."""
        if not (getattr(self, "_save_in_flight", False) or self._saving_now()):
            return False
        # 저장 문구로 띄운다 — 저장이 끝나면 함께 지워진다(닫는 탭의 안내가 다른 탭에 남지 않게)
        self.status.showMessage("저장 중입니다. 완료된 후 다시 시도하세요.", owner=self._save_owner)
        return True

    def _stage_selected(self, direction: str):
        if not self._diff_matrix or self._refuse_if_saving():
            return
        if self._shown_token != self._diff_token:
            # 키를 바꿔 다시 비교하는 동안 화면에는 옛 표가 남아 있다. 여기서 준비하면 새 표의 같은 좌표,
            # 곧 다른 행에 준비가 붙는다. 이 문구는 비교가 끝나면 결과로 바뀐다.
            self._read_message("비교 중입니다. 완료된 후 다시 시도하세요.")
            return

        cells = (
            self.panel_a.table.get_selected_cells()
            | self.panel_b.table.get_selected_cells()
        )
        # ★ 키 열/행 자동 보충은 하지 않는다 — **고른 셀만** 병합 준비된다.
        # 예전엔 선택 행에 키 열 0..key_col, 선택 열에 키 행 0..key_row 를 끼워 넣었다.
        # 그런데 키 열 왼쪽 열(#Description 등)은 키가 아니라 단지 고정 밴드에 있을 뿐이라,
        # E 열 셀 하나를 준비했는데 B~D 까지 함께 준비되는 문제가 있었다(신규 행은 전 열이
        # added 라 status 필터로도 안 걸러진다). 행/열 전체를 준비하려면 헤더로 전체를
        # 선택하면 된다 — 그때는 키 열/행이 '실제 선택'에 들어오므로 그대로 포함된다.
        picked = cells
        cells = staging.stageable_cells(self._diff_matrix, picked, {
            rc for rc in picked & self._formula_only if self._takes_formula(rc, direction)})
        if not cells:
            QMessageBox.information(self, "알림", self._formula_refusal(picked, direction)
                                    or "선택한 셀 중 변경된 셀이 없습니다.")
            return
        missing = self._target_lacks_sheet(direction)
        if missing:
            # 받는 파일에 없는 시트 — 시트를 새로 만드는 병합은 없다. 예전엔 준비를 받아 두고 저장할
            # 때마다 '작업 실패'로 막혀 다른 시트의 정상 준비까지 저장하지 못했다(검수 보완 2회차 F1).
            QMessageBox.information(
                self, "알림",
                f"{missing} 파일에 '{self._current_sheet}' 시트가 없어 병합할 수 없습니다.\n"
                "시트를 추가하는 병합은 지원하지 않습니다.")
            return

        # 대상 파일에 없는 열(한쪽에만 있는 열)은 준비하지 않는다. 쓰려면 열을 새로
        # 끼워야 하는데, 열 삽입은 그 오른쪽 모든 셀 참조·수식·서식을 밀어서 행 삽입과는
        # 비교가 안 되게 위험하다. 조용히 빼면 '준비했는데 저장이 안 됐다' 가 되므로 센다.
        # ★ 행째 확장보다 **먼저** 뺀다 — 쓸 수 없는 칸에서 확장이 시작되면, 대상에 없는 열을 고른
        #   사용자에게 거절 대신 고르지 않은 새 행이 통째로 준비됐다(검수 보완 F4).
        outside = self._json_extra_cells(cells, direction)
        cells -= outside
        if outside and not cells:
            QMessageBox.information(
                self, "알림",
                "선택한 셀은 JSON 표에 속하지 않는 항목입니다.\n"
                "이 항목은 비교만 지원하며 병합할 수 없습니다.")
            return
        skipped = self._unmergeable_cells(cells, direction)
        if skipped:
            cells -= skipped
            if not cells:
                QMessageBox.information(
                    self, "알림",
                    "선택한 열이 반대쪽 파일에 없습니다.\n"
                    "열을 추가하는 병합은 지원하지 않습니다.")
                return
        # 한쪽에만 있는 행은 행째로(반쪽 행 방지) — 규칙은 merge_build.expand_whole_rows.
        # 확장은 대상에 없는 열을 넣지 않지만, 같은 규칙으로 한 번 더 거른다.
        cells = expand_whole_rows(direction, self._diff_matrix, self._diff_row_meta or [],
                                  cells, self._diff_col_meta)
        cells -= self._unmergeable_cells(cells, direction)

        # 한쪽 전용 행은 복사 아니면 삭제 — 같은 행의 반대 방향 준비는 푼다(검수 보완 2회차 F4).
        released = opposite_on_one_side_rows(direction, self._diff_row_meta or [], cells,
                                             self._staged) - cells
        # undo 스택에 stage 동작 기록 — 덮어쓴 칸 · 푼 칸의 예전 방향도 함께 둬서 Ctrl+Z 가 원래대로
        # 되돌린다(예전엔 덮어쓴 칸까지 지워, 화면에 남은 칸과 저장이 쓰는 칸이 달라졌다).
        prev = [(cell, self._staged[cell]) for cell in cells | released
                if cell in self._staged and self._staged[cell] != direction]
        # 되돌릴 칸은 **이 동작으로 새로 준비된 칸**만 — 이미 같은 방향으로 준비된 칸까지 담으면, 행째
        # 확장으로 같은 행의 다른 칸을 다시 고른 Ctrl+Z 가 앞 동작의 준비까지 풀었다(검수 보완 3회차 F4).
        new = [cell for cell in cells if self._staged.get(cell) != direction]
        self._undo_stack.append(("stage", new, direction, prev))

        for cell in released:
            del self._staged[cell]
            self.panel_a._staged_display.pop(cell, None)
            self.panel_b._staged_display.pop(cell, None)
        for cell in cells:
            self._staged[cell] = direction

        # staged 셀에 대해 양쪽 패널의 셀값란 표시값(병합될 값)을 미리 계산.
        # 값으로 병합하므로 소스 side의 계산값을 양쪽 셀값란에 동일하게 표시한다.
        for (r, c) in cells:
            display = staging.staged_display_value(
                self._diff_matrix, r, c, self._staged[r, c])
            self.panel_a._staged_display[r, c] = display
            self.panel_b._staged_display[r, c] = display

        self._notify_cells(cells | released)
        self._silent_clear_selection()
        self.panel_a._selected_cell = None
        self.panel_b._selected_cell = None
        self.panel_a.cell_edit.clear()
        self.panel_a.cell_edit.setEnabled(False)
        self.panel_b.cell_edit.clear()
        self.panel_b.cell_edit.setEnabled(False)
        self._set_save_btn_state()
        note = ""
        if skipped:
            note = f"  | 반대쪽 파일에 없는 열 {len({c for _r, c in skipped})}개 제외됨"
        if outside:
            note += f"  | JSON 표에 속하지 않는 셀 {len(outside)}개 제외됨"
        if released:
            note += f"  | 같은 행의 반대 방향 병합 준비 {len(released)}개 해제됨"
        self._show_staged(f"병합 준비: 셀 {len(self._staged)}개{note}",
                          "  | [저장]을 클릭하면 파일에 반영됩니다.")

    # ── 선택 셀 언스테이징 (병합 준비 취소) ───────────────────────────────────────

    def _unstage_selected(self):
        if not self._staged or self._refuse_if_saving():
            return
        cells = (
            self.panel_a.table.get_selected_cells()
            | self.panel_b.table.get_selected_cells()
        )
        removed = {c for c in cells if c in self._staged}
        removed = whole_row_unstage(self._diff_row_meta or [], removed, self._staged)
        if not removed:
            QMessageBox.information(self, "알림", "선택한 셀 중 병합 준비 상태인 셀이 없습니다.")
            return
        # 취소도 Ctrl+Z 로 되살릴 수 있어야 한다 — 예전엔 stage 만 스택에 쌓여
        # '준비 → 취소 → Ctrl+Z' 가 취소를 되돌리지 않고 그 이전 준비를 지웠다.
        # 방향은 셀마다 다를 수 있으므로 (셀, 방향) 쌍으로 기록한다.
        self._undo_stack.append(
            ("unstage", [(cell, self._staged[cell]) for cell in removed]))
        for cell in removed:
            del self._staged[cell]
            self.panel_a._staged_display.pop(cell, None)
            self.panel_b._staged_display.pop(cell, None)
        self._notify_cells(removed)
        # 병합 준비와 동일하게, 취소 후에도 셀 선택 상태를 완전 초기화(요청).
        self._silent_clear_selection()
        self.panel_a._selected_cell = None
        self.panel_b._selected_cell = None
        self.panel_a.cell_edit.clear()
        self.panel_a.cell_edit.setEnabled(False)
        self.panel_b.cell_edit.clear()
        self.panel_b.cell_edit.setEnabled(False)
        self._set_save_btn_state()
        self._show_staged(
            f"병합 준비 취소: 셀 {len(removed)}개  | 남은 병합 준비: 셀 {len(self._staged)}개")

    # ── 저장 ─────────────────────────────────────────────────────────────────

    def _saving_now(self) -> bool:
        """저장 워커가 지금 돌고 있는가.

        끝난 워커는 deleteLater 로 C++ 객체가 사라지는데 파이썬 참조는 남는다. 그
        상태로 isRunning() 을 부르면 RuntimeError 가 난다 — 실기에서 저장을 한 번
        한 뒤 Ctrl+S 를 다시 누를 때마다 오류 창이 떴다. shutdown() 과 folder_view·
        main_window 의 종료 처리도 같은 이유로 RuntimeError 를 삼킨다.
        """
        w = self._staged_merge_worker
        if w is None:
            return False
        try:
            return w.isRunning()
        except RuntimeError:
            self._staged_merge_worker = None   # 죽은 참조는 끊어 둔다
            return False

    def _on_save_shortcut(self):
        """Ctrl+S — 병합 준비된 쪽을 저장한다(그 패널의 "저장"을 누른 것과 같다).

        어느 쪽을 쓸지는 **준비된 셀의 방향**이 정한다. B→A 로 준비했으면 A 파일,
        A→B 로 준비했으면 B 파일이다.

        양쪽에 다 준비가 걸려 있으면 **아무 쪽도 쓰지 않는다.** 어느 파일을 바꿀지는
        단축키가 임의로 정할 일이 아니고, 둘 다 쓰면 한 번의 Ctrl+S 가 파일 두 개를
        건드린다. 대신 어떻게 해야 하는지 상태바로 알린다.

        실제 저장은 _save_staged 가 한다 — 경로 없음·비엑셀·쓰기 불가 안내가 모두
        거기 있다. 여기서 미리 걸러 내면 그 안내가 조용히 사라진다(비엑셀 파일에
        준비해 두고 Ctrl+S 를 누르면 아무 일도 안 일어나는 것처럼 보인다).
        """
        if self._saving_now():
            return                      # 이미 저장 중 — 두 번째 워커를 띄우지 않는다
        sides = self._sides_with_staged()
        if not sides:
            return                      # 준비된 셀 없음 — 버튼도 꺼져 있다
        if len(sides) == 2:
            self.status.showMessage(
                "A, B 파일 모두 병합 준비가 있습니다. 저장할 파일의 [저장]을 클릭하세요.")
            return
        self._save_staged(sides[0])

    def _save_staged(self, side: str, *, allow_ref_breaks: bool = False):
        """side: 'a' 또는 'b' — 해당 파일만 저장. 병합 준비(staged)된 셀만 기록한다."""
        if getattr(self, "_save_in_flight", False) or self._saving_now():
            # 두 번째 저장이 첫 저장과 겹쳐 돌면, 첫 저장 전 좌표로 써서 다른 행을 지우고 덮었다
            # (검토 실측 — 저장 중에 Alt+→ 로 준비하면 버튼이 다시 켜져서 눌렸다).
            self.status.showMessage("저장 중입니다. 완료된 후 다시 시도하세요.")
            return
        path = self.panels[side].get_path()
        compared = getattr(self, "_compared_paths", None)
        if compared is not None and (self.panel_a.typed_path(), self.panel_b.typed_path()) != compared:
            QMessageBox.warning(
                self, "저장 중단",
                "입력한 경로가 현재 비교 중인 파일과 달라 저장을 중단했습니다.\n"
                "경로 입력란에서 Enter 키를 눌러 다시 비교하거나, 이전 경로로 되돌린 후 저장하세요.")
            return
        if getattr(self, "_stale_after_save", False):
            QMessageBox.warning(
                self, "저장 중단",
                "마지막 저장 후 파일을 다시 비교하지 못해 저장을 중단했습니다.\n"
                "새로고침(F5)한 후 다시 저장하세요.")
            return

        # JSON/uasset 등 비-xlsx 는 저장 미지원 — 사용자에게 안내 후 중단
        if path and os.path.splitext(path)[1].lower() not in SAVABLE_EXTS:
            QMessageBox.information(
                self, "저장할 수 없는 형식",
                f"{'A' if side == 'a' else 'B'} 파일은 비교만 지원하는 형식입니다.\n"
                f"병합 결과는 Excel 파일(.xlsx, .xlsm)에만 저장할 수 있습니다.",
            )
            return

        # 저장 대상 측이 실제로 쓸 내용이 있는지 확인
        # a 저장: b_to_a (B→A 방향) staged 셀만 / b 저장: a_to_b staged 셀만
        relevant_direction = DIR_B2A if side == "a" else DIR_A2B
        # 떠나 둔 시트의 이 방향 준비도 함께 쓴다(3파일 _sheets_to_write 와 같다).
        jobs = []
        for name, snap in self._sheet_cache.items():
            if name == self._current_sheet:
                continue
            st = {k: v for k, v in snap["staged"].items() if v == relevant_direction}
            if st:
                jobs.append((name, snap, st))
        # 함께 쓴 저장으로 파일이 바뀐 시트의 남은 준비 — 둔 좌표가 낡아 그 시트를 다시 읽어야 쓸 수 있다.
        carried = [name for name, c in self._sheet_carry.items()
                   if name != self._current_sheet
                   and any(d == relevant_direction for _i, d in c["staged"])]
        self._saving_carried = carried

        staged_for_side = ({k: v for k, v in self._staged.items() if v == relevant_direction}
                           if self._diff_matrix else {})
        if not staged_for_side and not jobs:
            if carried:
                self._reopen_carried_sheet(carried)
            # 직접 편집 기능이 제거되어 저장할 내용은 병합 준비 셀뿐
            return

        if not path:
            QMessageBox.warning(self, "알림",
                f"{'A' if side == 'a' else 'B'} 파일을 선택하세요.")
            return

        if _is_file_locked(path):
            # 쓸 수 없는 이유는 여럿이다 — 파일이 열려 있을 수도 있고, 읽기 전용일
            # 수도 있다(P4V 체크아웃 전이 특히 흔하다). 예전 문구는 '열려 있으므로'
            # 라고 단정해서, 권한 문제인데 파일을 찾아 닫게 만들었다. 쓰기 속성으로 확인되는
            # 읽기 전용만 단정하고 나머지는 가능성으로 쓴다(blocked_reason).
            self.refresh_read_only()
            QMessageBox.warning(
                self, "저장할 수 없음",
                f"파일을 저장할 수 없습니다.\n\n"
                f"{'A' if side == 'a' else 'B'} 파일: {path}\n\n"
                f"{merge_notes.blocked_reason(path)}"
            )
            return

        i_side = 0 if side == "a" else 1
        now_stat = _file_stat(path)
        if self._changed_outside(side) or any(
                snap["stats"] is not None and snap["stats"][i_side] != now_stat
                for _n, snap, _st in jobs):
            # 비교 뒤 화면 밖에서 바뀐 파일(P4 sync·다른 사람 편집·폴더 병합)에 비교 때의 행 번호로
            # 쓰면 다른 행을 덮는다(검수 실측: ID 3 을 준비했는데 행이 밀려 ID 2 가 덮임). 3파일과 같은 가드.
            # 함께 쓸 다른 시트도 그 시트를 읽을 때의 상태와 같아야 한다.
            save_guard.warn_changed_outside(self, path)
            return
        # 값을 가져올 쪽(소스)도 — 쓰기는 소스 파일을 비교 때의 행 번호로 다시 열어 값의 종류·서식을 가져온다.
        # 소스에 행이 끼면 다른 행의 종류가 붙어 숫자 30 이 글자 '30' 으로 조용히 저장되거나, 원인을 알 수 없는
        # '저장 검증 실패' 로 막혔다(검수 보완 F2 · F3).
        src_side = "b" if side == "a" else "a"
        src_file = self.panels[src_side].get_path()
        src_stat = _file_stat(src_file) if src_file else None
        if self._changed_outside(src_side) or any(
                snap["stats"] is not None and snap["stats"][1 - i_side] != src_stat
                for _n, snap, _st in jobs):
            save_guard.warn_changed_outside(self, src_file, source=True)
            return

        # '수식 포함' 은 저장을 누른 지금의 상태로 끝까지 간다(저장하는 동안 버튼은 꺼진다)
        with_formulas = self._with_formulas()
        # 결과가 없는 수식은 빈 셀로 저장된다 — 쓰기 전에 묻는다(#REF! 를 묻고 다시 온 저장은 이미 물었다).
        # '수식 포함' 이면 수식째 들어갈 수 있다 — 옮겨 보아야 알므로 워커가 SaveRisks 로 묻는다
        if not allow_ref_breaks and not with_formulas and not save_guard.confirm_uncached(self, save_guard.uncached_sources(
                [(self._current_sheet, self._diff_matrix, self._diff_row_meta, self._diff_col_meta,
                  staged_for_side)]
                + [(name, snap["matrix"], snap["row_meta"], snap["col_meta"], st) for name, snap, st in jobs],
                merge_notes.layout2(relevant_direction), {relevant_direction: src_file})):
            return

        # 저장하지 않는 쪽 경로를 빈 문자열로 전달 → Worker가 해당 파일은 건드리지 않음
        path_a = path if side == "a" else ""
        path_b = path if side == "b" else ""

        self._saving_side = side
        self._saving_path = path
        self._saving_jobs = jobs
        # 쓰지 않는 다른 시트 중 지금 파일 상태를 기준으로 둔 것 — 저장이 끝나면 새 상태로 옮긴다
        # (이 저장은 그 시트를 건드리지 않는다). 밖에서 이미 바뀐 것을 기준으로 둔 시트는 그대로 둬서
        # 가드가 계속 막게 한다.
        self._saving_rebase = [snap for name, snap in self._sheet_cache.items()
                               if name != self._current_sheet
                               and snap["stats"] is not None and snap["stats"][i_side] == now_stat
                               and all(snap is not j[1] for j in jobs)]
        # 저장한 뒤 아직 다시 열지 않은 시트도 같다
        self._saving_rebase += [c for c in self._sheet_carry.values()
                                if c["stats"] is not None and c["stats"][i_side] == now_stat]
        # 이번 저장이 실제로 쓰는 준비 — 끝나면 **이것만** 병합됨으로 옮긴다. 저장이 도는 동안
        # 표의 Alt+→/우클릭은 그대로 살아 있어서, 그 사이에 건 준비까지 옮기면 파일에 없는
        # 칸이 파랑으로 보이고 다시 저장할 수도 없었다(검토 실측 — 3파일과 같은 결함).
        self._saving_staged = dict(staged_for_side)
        self._saving_keys = self._key_renames(jobs, staged_for_side, i_side)
        self._saving_ctx = self._carry_ctx()
        self._saving_gen = getattr(self, "_compare_gen", 0)
        # 저장 완료 창에 적을 숫자 — 끝난 뒤에는 화면 값이 이미 바뀌어 셀 수 없다. '수식 포함' 저장은 워커가 센다
        self._saving_notes = "" if with_formulas else self._notes_of(
            [(self._diff_matrix, self._diff_row_meta, self._diff_col_meta, staged_for_side,
              self._formula_flags, self._current_sheet)]
            + [(snap["matrix"], snap["row_meta"], snap["col_meta"], st, snap["flags"], name)
               for name, snap, st in jobs])
        self._set_buttons_enabled(False)
        self.status.showMessage("저장 중...", owner=self._save_owner)
        self.status.begin_busy(owner=self._save_owner)

        # 서식 병합용 소스 = 저장 대상의 반대편 파일 (a2b는 A, b2a는 B)
        other = "b" if side == "a" else "a"
        src_path = self.panels[other].get_path()

        self._staged_merge_worker = StagedMergeWorker(
            path_a, path_b, list(self._diff_matrix),
            list(self._diff_row_meta),
            staged_for_side,
            self._current_sheet,
            src_path, self._current_sheet,
            self._diff_col_meta,
            extra_jobs=[(list(snap["matrix"]), list(snap["row_meta"]), st, name, snap["col_meta"])
                        for name, snap, st in jobs],
            allow_ref_breaks=allow_ref_breaks,
            # 위에서 비교 때와 같다고 확인한 상태 — 질문 창이 떠 있거나 쓰는 동안 바뀌면 워커가 멈춘다
            expect={p: st for p, st in ((src_file, src_stat), (path, now_stat)) if p},
            with_formulas={self._current_sheet: _formula_head(self._key_row, self._key_cols),
                           **{name: _formula_head(*snap["key"][:2]) for name, snap, _st in jobs}}
            if with_formulas else None,
        )
        self._save_in_flight = True
        self._staged_merge_worker.ref_breaks.connect(self._on_ref_breaks)
        self._staged_merge_worker.done.connect(self._on_staged_saved)
        self._staged_merge_worker.error.connect(self._on_save_error)
        self._staged_merge_worker.finished.connect(self._staged_merge_worker.deleteLater)
        self._staged_merge_worker.start()

    def _reopen_carried_sheet(self, names):
        """저장할 준비가 '다시 찾을 것'(앞 저장으로 파일이 바뀐 시트)에만 있다 — 그 시트를 다시 열어
        준비를 되살린다. 예전엔 저장 버튼이 꺼지고 Ctrl+S 가 아무 말 없이 아무것도 하지 않았는데, 닫을
        때는 그 준비를 세어 물었다(검수 보완 F1)."""
        name = names[0]
        QMessageBox.information(
            self, "시트 다시 불러오기",
            f"'{', '.join(names)}' 시트는 이전 저장으로 파일이 변경되어 다시 불러와야 "
            f"저장할 수 있습니다.\n'{name}' 시트를 열고 병합 준비를 복원합니다. 내용을 확인한 후 다시 저장하세요.")
        if name in self._sheet_names:
            self.sheet_tabs.setCurrentIndex(self._sheet_names.index(name))

    def _changed_outside(self, side: str) -> bool:
        """side 파일이 비교할 때(읽기 직전)와 다른가 — 수정 시각·크기로 본다(3파일 _out_stats 와 같다).
        비교 없이 화면만 채운 경우(시험)는 기준이 없어 막지 않는다."""
        stats = getattr(self, "_compared_stats", None)
        compared = getattr(self, "_compared_paths", None)
        if stats is None or compared is None:
            return False
        i = 0 if side == "a" else 1
        return _file_stat(compared[i]) != stats[i]

    def on_files_changed_outside(self, paths) -> bool:
        """MainWindow 가 알린다 — paths(정규화한 절대 경로) 중 이 화면이 비교한 파일이 바뀌었다(폴더 병합 등).
        이 탭과 관계있으면 True.

        병합 준비가 없으면 바로 다시 비교한다. 있으면 준비를 버리지 않는다 — 대신 저장은 위의 가드가
        막고, 상태바에 다시 비교가 필요하다고 알린다(탭을 다시 볼 때도 MainWindow 가 이 안내를 띄운다)."""
        compared = getattr(self, "_compared_paths", None) or (
            self.panel_a.get_path(), self.panel_b.get_path())
        mine = {os.path.normcase(os.path.abspath(p)) for p in compared if p}
        if not mine & set(paths):
            return False
        if self.pending_cells() or self._saving_now() or getattr(self, "_save_in_flight", False):
            self._external_note = ("파일이 외부에서 변경되었습니다. 병합 준비를 유지하기 위해 자동으로 "
                                   "다시 비교하지 않았습니다. 새로고침(F5)하세요.")
            if self.isVisible():
                self.status.showMessage(self._external_note)
        elif self.isVisible():
            self._external_note = ""
            self._reread()
        else:
            # 보이지 않는 탭은 다시 볼 때 비교한다(on_tab_shown).
            # 그 전에 저장하려 해도 위의 가드가 막는다.
            self._refresh_when_shown = True
        return True

    def on_tab_shown(self):
        """MainWindow 가 이 탭을 앞에 놓을 때 — 미뤄 둔 다시 비교를 하거나 안내를 다시 띄운다."""
        if getattr(self, "_focus_when_shown", False):
            self._focus_when_shown = False
            self.panel_a.table.setFocus()    # 지금 포커스는 Qt 가 고른 칸이라 다시 가리지 않는다
        if getattr(self, "_refresh_when_shown", False):
            self._refresh_when_shown = False
            if not self.pending_cells():
                self._reread()
                return
        note = getattr(self, "_external_note", "")
        if note:
            self.status.showMessage(note)

    @pyqtSlot(object)
    def _on_save_error(self, msg: str):
        self._save_in_flight = False
        self._saving_jobs = []
        self._saving_rebase = []
        changed = getattr(self._staged_merge_worker, "changed_path", None)
        if changed:
            # 저장하는 동안 외부에서 바뀌었다 — 파일은 쓰지 않았고 준비는 그대로다
            self.status.end_progress(owner=self._save_owner)
            self._set_buttons_enabled(True)
            save_guard.warn_changed_outside(self, changed, source=changed != self._saving_path)
        else:
            self._on_error(msg, saving=True)
        if getattr(self, "_compare_after_save", False) and not self._closing:
            self._run_compare()

    @pyqtSlot(object)
    def _on_ref_breaks(self, breaks):
        save_guard.on_two_way_ref_breaks(self, self._saving_side, self._staged_merge_worker, breaks)

    @pyqtSlot(int)
    def _on_staged_saved(self, count: int):
        notes = self._saving_notes or getattr(self._staged_merge_worker, "notes", "")
        self._saving_notes = ""
        formulas = getattr(self._staged_merge_worker, "formulas", None)
        result = merge_notes.formula_result_text(formulas)
        done_msg = ((f"셀 {count}개를 저장했습니다." if count or not result else "저장된 셀이 없습니다.")
                    + (f"\n{result}" if result else "") + (f"\n{notes}" if notes else "")
                    + save_guard.unmoved_note(self._staged_merge_worker)
                    + save_guard.recalc_note(self._staged_merge_worker))
        self._save_in_flight = False
        self.status.discard_progress(self._save_owner)
        # 저장으로 대상 파일이 바뀌었으니 값 캐시를 무효화(다음 로드가 새 내용을 읽도록).
        # mtime 키만으로도 자동 무효화되지만, 정확성을 위한 명시적 방어.
        clear_values_cache()
        renamed = self._rename_saved_keys()
        if self._closing:
            QMessageBox.information(self, "저장 완료", done_msg)
            return
        self.refresh_read_only()
        written = getattr(self, "_saving_path", "")
        ctx, self._saving_ctx = getattr(self, "_saving_ctx", None), None
        gen, self._saving_gen = getattr(self, "_saving_gen", None), None
        sheets_note = self._finish_sheet_jobs(written)
        if written:
            self.file_saved.emit(written)   # 그 파일이 든 폴더 비교 탭이 목록을 다시 판정한다(gaps-04)
        side = getattr(self, "_saving_side", None)
        if gen is not None and gen != getattr(self, "_compare_gen", 0):
            # 저장 중에 새 비교가 시작됐다(파일을 새로 넣음 등) — 그 비교는 저장이 끝난 뒤 파일을
            # 읽는다(_run_compare 가 기다린다). 옛 좌표를 지금 화면에 옮기지 않는다.
            self._saving_staged = None
            if getattr(self, "_compare_after_save", False):
                self.status.showMessage(f"저장 완료: 셀 {count}개  | 새 비교를 시작합니다.")
                self._run_compare()          # 저장 중에 미뤄 둔 비교 — 이제 저장된 파일을 읽는다
            else:
                self.status.showMessage(f"저장 완료: 셀 {count}개")
                self._preview_saved(written)
            QMessageBox.information(self, "저장 완료", done_msg)
            return
        if ctx is not None and ctx != self._carry_ctx():
            # 저장을 시작한 시트·파일·키가 아니다 — 저장한 칸 좌표를 지금 화면에 옮기면 다른
            # 칸에 '병합됨'이 붙는다. 옮기지 않고 지금 화면을 파일에서 다시 읽는다.
            self._saving_staged = None
            self._set_buttons_enabled(True)
            if self._reload_after_save():
                self.status.showMessage(
                    f"저장 완료: 셀 {count}개  | 현재 화면을 다시 비교합니다.")
            QMessageBox.information(self, "저장 완료", done_msg)
            return

        # ── 저장한 side에 해당하는 staged만 확정 반영 ────────────────────────
        relevant_direction = DIR_B2A if side == "a" else DIR_A2B
        saved_staged = getattr(self, "_saving_staged", None)
        self._saving_staged = None
        if saved_staged is None:     # 저장 경로를 거치지 않고 부른 경우(테스트) — 지금 준비
            saved_staged = {k: v for k, v in self._staged.items() if v == relevant_direction}
        # 수식을 옮길 수 없어 파일을 그대로 둔 셀 — 병합하지 않았고, 준비를 남기면 저장할 때마다 되풀이된다
        skipped = formulas.skipped_cells.get(self._current_sheet, set()) if formulas else set()
        for k in skipped:
            for held in (saved_staged, self._staged, self.panel_a._staged_display, self.panel_b._staged_display):
                held.pop(k, None)
        staged_cells = set(saved_staged.keys())

        # staged 방향대로 diff_matrix 확정 반영
        for (r, c), direction in saved_staged.items():
            if r < len(self._diff_matrix) and c < len(self._diff_matrix[r]):
                _, a_val, b_val = self._diff_matrix[r][c]
                if direction == DIR_A2B:
                    b_val = a_val
                else:
                    a_val = b_val
                self._set_matrix_cell(r, c, (STATUS_SAME, a_val, b_val))

        # 저장한 칸의 staged 제거 — 저장 중에 새로 건 준비는 남긴다(아직 파일에 없다)
        for k, d in saved_staged.items():
            if self._staged.get(k) == d:
                del self._staged[k]
        self._merged_cells |= staged_cells
        # 확정 저장은 되돌릴 수 없다. 남겨 두면 Ctrl+Z 가 이미 사라진 staged 를
        # 지우려 들며 아무 반응 없이 항목만 소모한다.
        self._undo_stack.clear()

        self._drop_value_notes()     # 바뀐 파일로 다시 확인한다 — 그사이 옛 표시로 행을 보이지 않는다
        # 저장으로 status가 modified→same이 되어 행 가시성·미니맵이 바뀔 수 있어 refilter 필요.
        self._notify_cells(staged_cells | skipped, refilter=True)
        self._silent_clear_selection()
        self._set_buttons_enabled(True)
        self.status.showMessage(f"저장 완료: 셀 {count}개{sheets_note}")
        # ★ 파일이 바뀌었으니 좌표(row_meta·원본 데이터)를 새로 잡는다. 화면 값만 '같음'으로
        #   고치고 좌표를 그대로 두면, 같은 화면에서 한 번 더 저장할 때 옛 행 번호로 써서
        #   엉뚱한 행에 값이 들어갔다(실측: B 의 2행을 지운 뒤 ID=3 저장 → 사라진 4행 자리에
        #   ['', 'a3-new'] 가 새로 생김). 저장 검증은 '계획대로 썼나' 만 봐서 통과했다.
        #   병합 표시와 다른 쪽 병합 준비는 키·열로 다시 찾아 되살린다.
        self._reload_after_save(renamed.get(self._current_sheet))
        QMessageBox.information(self, "저장 완료", done_msg)

    # ── 저장 뒤 다시 비교 ─────────────────────────────────────────────────────

    def _row_names(self, keep: int) -> _RowNames:
        """지금 표의 행 이름 — keep 은 저장이 쓰지 않은 파일(0 A · 1 B)."""
        return _RowNames(self._diff_matrix, self._diff_row_meta, self._key_row, self._key_cols,
                         self._by_content, keep)

    def _key_renames(self, jobs: list, staged: dict, side: int) -> list:
        """이번 저장으로 머리글이 바뀌는 묶은 키의 기억 [(시트, _key_owners, 저장 뒤의 기억)] — 저장이 끝나면 고쳐 적는다."""
        out = []
        for name, key, own, raw, *cells in [
                (self._current_sheet, (self._key_row, one_key(self._key_cols)), self._key_owners() if staged else {},
                 self._raw_data["ab"[side]], self._diff_matrix, self._diff_row_meta, self._diff_col_meta, staged),
                *((name, snap["key"], snap["own"], snap["raw"][side], snap["matrix"], snap["row_meta"], snap["col_meta"], st)
                  for name, snap, st in jobs)]:
            if side not in own or len(own[side][1]) < 2:
                continue
            try:
                # 기억에 적힌 열 번호는 낡았을 수 있다(밖에서 열이 끼거나 빠짐) — 지금 화면의 열로 적는다
                cols = key_cols(file_keys(cells[2], key[1])[side])
                now = _key_after_write(key[0], cols, own[side][2], raw, *cells, side)
                if now is not None:
                    out.append((name, own, now))
            except Exception:       # noqa: BLE001  기억을 고쳐 적지 못한다고 저장까지 막지 않는다 — 다음에 열 때 ⚠ 로 알린다
                continue
        return out

    def _rename_saved_keys(self) -> dict:
        """저장한 시트들의 묶은 키 기억을 새 머리글로 고쳐 적는다 → {시트: {파일: 새 기억}}. 그 시트를 다시 읽을 때까지 미루면, 탭을
        닫거나 새로고침한 경우 앱이 스스로 바꾼 이름 때문에 키를 잃는다. 그사이 다른 탭에서 새로 고른 키는 덮지 않는다.
        다시 읽으면 실제 머리글로 한 번 더 적는다(_on_loaded — own 이 새 기억을 가리켜야 한다)."""
        path, side = getattr(self, "_saving_path", ""), 0 if getattr(self, "_saving_side", "a") == "a" else 1
        keys, self._saving_keys = getattr(self, "_saving_keys", []), []
        done = {}
        for name, own, now in keys:
            if load_sheet_keys2(path, name) == own[side]:
                save_sheet_keys2(path, name, *now)
                own[side] = now
                done[name] = {side: now}
        return done

    def _finish_sheet_jobs(self, path: str) -> str:
        """함께 쓴 다른 시트를 '저장 뒤 다시 찾을 것'으로 바꾼다 → 상태바에 덧붙일 말.

        그 시트는 파일이 바뀌어(행이 지워지거나 붙음) 둔 좌표가 낡았다 — 다시 열 때 파일을 다시 읽고
        병합 표시·남은 준비를 키·열로 다시 찾는다(지금 시트의 저장 뒤 다시 비교와 같은 규칙)."""
        jobs, self._saving_jobs = getattr(self, "_saving_jobs", []), []
        rebase, self._saving_rebase = getattr(self, "_saving_rebase", []), []
        side = getattr(self, "_saving_side", "a")
        i_side = 0 if side == "a" else 1
        # 워커가 파일을 바꾼 직후에 뜬 상태 — 그 뒤에 외부에서 바뀐 것까지 앱이 쓴 것으로 보지 않는다
        saved = getattr(self._staged_merge_worker, "saved_stats", None) or {}
        now = (saved.get(path) or _file_stat(path)) if path else None
        for snap in rebase:
            stats = list(snap["stats"])
            stats[i_side] = now
            snap["stats"] = tuple(stats)
        names = []
        self._saved_stat = path, now             # 지금 시트를 다시 읽을 때도 쓴다(_reload_after_save)
        formulas = getattr(self._staged_merge_worker, "formulas", None)
        for name, snap, cells in jobs:
            names.append(name)
            for rc in formulas.skipped_cells.get(name, ()) if formulas else ():
                cells.pop(rc, None)              # 쓰지 않은 셀 — 지금 시트와 같다(_on_staged_saved)
                snap["staged"].pop(rc, None)
            self._sheet_counts.pop(name, None)       # 저장으로 바뀌었다 — 다시 열 때 센다
            if self._sheet_cache.get(name) is snap:
                del self._sheet_cache[name]
                carry = self._sheet_carry[name] = _carry_from_snap(name, snap, 1 - i_side, cells)
                carry["stats"] = self._stats_after_save(snap["paths"], snap["stats"])
        self._sync_sheet_tips()
        note = f" (다른 시트 {len(names)}개 포함: {', '.join(names)})" if names else ""
        carried, self._saving_carried = getattr(self, "_saving_carried", []), []
        if carried:
            note += (f"  | {', '.join(carried)} 시트의 병합 준비는 저장되지 않았습니다. "
                     "해당 시트를 열어 확인한 후 다시 저장하세요.")
        return note

    def _stats_after_save(self, paths, stats):
        """비교할 때의 두 파일 상태(stats)에서 방금 저장한 파일만 저장 직후의 상태로 바꾼 것."""
        path, now = getattr(self, "_saved_stat", ("", None))
        return stats and tuple(now if p == path else s for p, s in zip(paths or ("", ""), stats))

    def _carry_ctx(self) -> tuple:
        pa, pb = (getattr(self, "_compared_paths", None)
                  or (self.panel_a.get_path(), self.panel_b.get_path()))
        return (pa, pb, self._current_sheet, one_key(self._key_cols), self._key_row)

    def _reload_after_save(self, renamed=None) -> bool:
        """저장한 파일을 다시 읽어 다시 비교한다 → 시작했으면 True. renamed: 방금 고쳐 적은 이 시트의 기억(_rename_saved_keys).

        못 하면(비교한 파일이 없어짐) 조용히 넘어가지 않는다 —
        좌표가 낡은 채로 남아 다음 저장이 엉뚱한 행을 덮거나 지웠다(검토 실측). 남은 준비를 풀고,
        다시 비교할 때까지 저장을 막는다."""
        compared = getattr(self, "_compared_paths", None)
        if compared is None:
            # 저장하는 동안 칸을 비워 비교가 없다(또는 실제 비교 없이 저장 완료 처리만 흉내 내는 시험)
            self._preview_saved(getattr(self, "_saving_path", ""))
            return False
        if ((self.panel_a.get_path(), self.panel_b.get_path()) != compared
                or not all(os.path.isfile(p) for p in compared)):
            self._staged.clear()
            for p in (self.panel_a, self.panel_b):
                p._staged_display.clear()
            self._undo_stack.clear()
            self._stale_after_save = True
            self._notify_cells(set())
            self._set_buttons_enabled(True)
            self.panel_a.table.viewport().update()
            self.panel_b.table.viewport().update()
            self.status.showMessage(
                "저장은 완료되었으나 파일을 다시 비교하지 못했습니다. "
                "남은 병합 준비가 해제되었습니다. 경로를 확인한 후 새로고침(F5)하세요.")
            return False
        keep = 1 if getattr(self, "_saving_side", "a") == "a" else 0     # 이번에 쓰지 않은 파일
        # 키를 바꾸고 다시 비교하는 중에 다른 시트의 저장이 끝났으면 화면의 표는 옛 키의 것이다 — 이을 것이 없고, 새 키는 기억에 있다
        self._post_save_carry = None
        if self._shown_token == self._diff_token:
            carry = self._post_save_carry = _carry_from_snap(self._current_sheet, self._snapshot(), keep, {})
            carry["own"] = {**carry["own"], **(renamed or {})}
            carry["stats"] = self._stats_after_save(compared, carry["stats"])
        clear_values_cache()
        self._run_compare()
        return True

    def _apply_post_save_carry(self) -> str:
        """다시 비교한 매트릭스에 병합 표시·병합 준비를 되살린다 → 상태바에 덧붙일 말."""
        carry, self._post_save_carry = self._post_save_carry, None
        rows = self._row_names(carry["keep"])
        found: dict = {}                     # 행 이름 → 새 화면 행(칸마다 다시 찾지 않게)
        ncols = len(self._diff_matrix[0]) if self._diff_matrix else 0
        cols = {_col_name(self._diff_col_meta, c): c for c in range(ncols)}

        def where(ident):
            name, col = ident
            if name not in found:
                found[name] = rows.find(name)
            r, c = found[name], cols.get(col)
            return None if (r is None or c is None) else (r, c)

        for ident in carry["merged"]:
            rc = where(ident)
            if rc is not None:
                self._merged_cells.add(rc)
        self._nav_pos = _find_nav_pos(carry.get("nav"), rows, cols)
        if "excluded" in carry:
            self._excluded_cols.clear()
            self._excluded_cols.update(cols[i] for i in carry["excluded"]
                                       if i in cols and cols[i] not in self._key_cols)
            self.panel_a.table.set_excluded_cols(self._excluded_cols)
            self.panel_b.table.set_excluded_cols(self._excluded_cols)
        # 셀값란 표시값은 옛 좌표 것이다 — 행이 지워지거나 붙으면 다른 칸의 값을 보여 준다
        # (검토 실측). 비우고 되살린 준비만 새 좌표로 다시 만든다(병합 칸은 지금 값이 곧 결과).
        for p in (self.panel_a, self.panel_b):
            p._staged_display.clear()
        lost = carry["lost"]
        formulas = carry.get("formulas", ())
        for ident, d in carry["staged"]:
            rc = where(ident)
            if rc is None or (self._is_same(rc) and ident not in formulas):
                lost += 1
                continue
            self._staged[rc] = d
            shown = staging.staged_display_value(self._diff_matrix, rc[0], rc[1], d)
            self.panel_a._staged_display[rc] = shown
            self.panel_b._staged_display[rc] = shown
        return "  | 저장 후 다시 비교함" + _released_note(lost)

    def _on_error(self, msg: str, *, saving=False):
        self._post_save_carry = None   # 다시 읽기가 실패했다 — 다음 비교에 옛 결정을 걸지 않는다
        if self._pending_sheet_diff and self._sheet_check == "busy":
            self._set_sheet_check("failed")      # 첫 비교가 끝나야 시작하는 판정 — 아직 돌지 않았다
        self.status.end_progress(owner=self._save_owner if saving else self._read_owner)
        if not self._diff_matrix and not saving:
            compared = self._compared_paths, self._compared_stats
            self._reset_compare_state()
            # 다른 시트에 둔 병합 준비를 저장할 때 경로를 대조하고, 저장한 뒤 다시 비교하는 데 쓴다
            self._compared_paths, self._compared_stats = compared
        self._set_buttons_enabled(True)
        line = getattr(msg, "line", "")
        self.status.showMessage(line or f"오류: {msg}")
        QMessageBox.critical(self, "오류", msg if line else f"작업을 완료하지 못했습니다.\n\n{msg}")

    def _undo(self):
        """Ctrl+Z — 병합 준비/준비 취소를 한 단계씩 되돌린다.

        스택 항목은 현재 매트릭스의 좌표를 가리키므로, 매트릭스를 재계산하는 경로와
        저장 확정에서 스택을 비운다(선언부 주석 참조). 그 정리가 없으면 옛 좌표로
        지금 화면의 엉뚱한 셀을 건드린다.
        """
        if self._refuse_if_saving():
            return
        if not self._undo_stack:
            self.status.showMessage("실행 취소할 작업이 없습니다.")
            return
        entry = self._undo_stack.pop()
        kind = entry[0]
        if kind == "stage":
            cells = list(entry[1])
            prev = entry[3] if len(entry) > 3 else []
            for cell in cells:
                self._staged.pop(cell, None)
                self.panel_a._staged_display.pop(cell, None)
                self.panel_b._staged_display.pop(cell, None)
            # 이 준비가 덮어쓴 · 푼 칸은 예전 방향으로 되살린다
            for (r, c), old in prev:
                self._staged[r, c] = old
                display = staging.staged_display_value(self._diff_matrix, r, c, old)
                self.panel_a._staged_display[r, c] = display
                self.panel_b._staged_display[r, c] = display
            cells += [cell for cell, _d in prev if cell not in set(cells)]
            if entry[1] or prev:
                msg = f"실행 취소: 병합 준비 {len(entry[1])}개 해제"
                restored = sum(1 for cell, _d in prev if cell not in set(entry[1]))
                if restored:
                    msg += f", {restored}개 복원"
            else:
                msg = "실행 취소: 변경된 셀 없음"
        elif kind == "unstage":
            _, pairs = entry
            cells = [cell for cell, _d in pairs]
            for (r, c), direction in pairs:
                self._staged[r, c] = direction
                # 셀값란 표시값은 stage 경로와 같은 규칙으로 다시 만든다.
                display = staging.staged_display_value(
                    self._diff_matrix, r, c, direction)
                self.panel_a._staged_display[r, c] = display
                self.panel_b._staged_display[r, c] = display
            msg = f"실행 취소: 병합 준비 {len(cells)}개 복원"
        else:
            return
        self._silent_clear_selection()
        self.panel_a._selected_cell = None
        self.panel_b._selected_cell = None
        self._notify_cells(cells)
        self._set_save_btn_state()
        self._show_staged(f"{msg}  | 남은 병합 준비: 셀 {len(self._staged)}개")

    # ── 유틸 ──────────────────────────────────────────────────────────────────

    def _refresh_tables(self):
        """전체 리셋 경로 — 매트릭스 자체가 재계산됐을 때만 사용.
        stage/unstage/편집/저장확정/undo는 _notify_cells()로 부분 갱신한다."""
        self._invalidate_find_cache()
        self.panel_a.populate(self._diff_matrix, self._merged_cells, self._staged,
                              self._diff_row_meta, self._excluded_cols,
                              self._diff_col_meta)
        self.panel_b.populate(self._diff_matrix, self._merged_cells, self._staged,
                              self._diff_row_meta, self._excluded_cols,
                              self._diff_col_meta)
        # populate가 모델의 수식 플래그를 리셋하므로, 보관본이 있으면 다시 반영.
        self._apply_formula_flags()
        self._apply_diff_filter()

    def _notify_cells(self, cells, refilter=False):
        """부분 갱신 경로 — 상태(dict/set)는 이미 변형된 뒤 호출된다.
        양쪽 모델에 최소 범위 dataChanged만 방출해 전체 repopulate를 피한다.

        refilter: 행 가시성/미니맵 재계산 여부. stage/unstage/undo는 diff_matrix status를
        바꾸지 않아(가시성·미니맵 모두 status에만 의존) 재계산이 불필요 → 기본 False로 O(R×C)
        스캔을 건너뛴다. 저장 확정(status→same)만 refilter=True로 재적용한다."""
        self.panel_a.table.model().notify_cells(cells)
        self.panel_b.table.model().notify_cells(cells)
        if refilter:
            self._apply_diff_filter()

    def _scroll_tables_top_left(self):
        """양쪽 패널 스크롤을 좌상단(0,0)으로 초기화."""
        for tbl in (self.panel_a.table, self.panel_b.table):
            tbl.verticalScrollBar().setValue(0)
            tbl.horizontalScrollBar().setValue(0)

    def _silent_clear_selection(self):
        """기존 populate가 선택을 조용히 초기화하던 동작 재현.
        _populating 플래그로 selectionChanged 핸들러(자동 편집 적용)를 차단한다.
        선택 범위뿐 아니라 현재 인덱스(포커스 셀 테두리)까지 지워 완전 초기화한다 —
        병합 준비/저장/취소 후 해당 셀이 여전히 선택된 것처럼 보이던 문제 방지.
        서 있던 칸은 기억해 다음/이전 변경이 거기서 이어 간다."""
        self._keep_nav_pos()
        for p in (self.panel_a, self.panel_b):
            tbl = p.table
            tbl._populating = True
            try:
                tbl.clearSelection()
                sm = tbl.selectionModel()
                if sm is not None:
                    sm.clearCurrentIndex()
            finally:
                tbl._populating = False
            p._refresh_cell_edit_from_selection()     # 고른 셀이 없으면 셀값란도 비운다(3파일과 같다)

    def _on_columns_exclude_set(self, cols: list, exclude: bool):
        """헤더 우클릭 → cols 일괄 제외/해제.
        키 열은 변경 검사에서 제외할 수 없으므로 제외 추가 경로에서 방어적으로 걸러낸다."""
        if not cols:
            return
        if exclude:
            new_cols = staging.excludable_cols(cols, self._key_cols, self._excluded_cols)
            if not new_cols:
                return
            for c in new_cols:
                self._excluded_cols.add(c)
            # 기존 병합 준비는 유지한다 — 제외는 표시·집계 전용이라 사용자가 명시적으로
            # 지시한 병합을 취소할 이유가 없다. (준비 셀은 제외 회색이 아니라 준비 색으로
            # 보이므로 '숨겨진 채 저장되는' 위험도 없다.)
        else:
            for c in cols:
                self._excluded_cols.discard(c)
        # set_excluded_cols가 모델에 열 단위 dataChanged + 헤더 갱신을 방출한다
        self.panel_a.table.set_excluded_cols(self._excluded_cols)
        self.panel_b.table.set_excluded_cols(self._excluded_cols)
        self._remember_excluded()      # 사용자 조작 → 이 파일엔 이 제외를 기억
        self._silent_clear_selection()
        self._apply_diff_filter()
        # 제외/해제 시 스크롤을 좌상단으로 초기화(변경점 필터로 행 구성이 바뀌므로 위치 재설정).
        self._scroll_tables_top_left()
        self._set_save_btn_state()
        excl_letters = ", ".join(get_column_letter(c + 1) for c in sorted(self._excluded_cols))
        excl_msg = excl_letters if excl_letters else "없음"
        self.status.showMessage(
            f"비교 제외 열: {excl_msg}  | {self._change_counts().text()}"
        )

    def _sync_splitter(self, src, dst):
        """한쪽 패널의 셀값란 높이 조절을 반대 패널에 미러."""
        if getattr(self, "_syncing_split", False):
            return
        self._syncing_split = True
        try:
            dst.v_split.setSizes(src.v_split.sizes())
        finally:
            self._syncing_split = False

    def _mirror_scroll(self, src: ExcelTableView, dst: ExcelTableView, orient: str, value: int):
        """A↔B 스크롤 미러 — 재진입 가드로 무한 ping-pong 방지(folder_view와 동일 패턴).
        dst.setValue가 스크롤바 최댓값 차이로 다른 값에 clamp돼 valueChanged를 되쏘아도
        가드가 재진입을 막아 한 번만 반영된다."""
        if self._syncing_scroll:
            return
        self._syncing_scroll = True
        try:
            bar = (dst.horizontalScrollBar() if orient == "h"
                   else dst.verticalScrollBar())
            bar.setValue(value)
        finally:
            self._syncing_scroll = False

    def _sync_selection(self, src: ExcelTableView, dst: ExcelTableView):
        if self._syncing_selection or src._populating or dst._populating:
            return
        # 드래그 진행 중이면 미러를 보류한다 — 종료 시 drag_selection_finished 로 1회만
        # 수행된다(매 스텝 전범위 ClearAndSelect 미러가 O(선택셀수)라 극심한 지연).
        if getattr(src, "_drag_selecting", False):
            return
        self._syncing_selection = True
        try:
            dst.mirror_selection_from(src)
            # mirror_selection 중 _populating=True라 _on_table_selection_changed가 막히므로
            # 반대쪽 패널의 cell_edit을 수동으로 갱신
            dst_panel = self.panel_a if dst is self.panel_a.table else self.panel_b
            dst_panel._sync_cell_edit()
        finally:
            self._syncing_selection = False

    def _keep_mask(self) -> int:
        """제외 열을 뺀 '검사 대상 열' 마스크 — 행 마스크와 AND 해 변경 여부를 본다."""
        cols = len(self._diff_matrix[0]) if self._diff_matrix else 0
        return keep_mask(cols, self._excluded_cols)

    def _row_masks_checked(self) -> list:
        """행 마스크 — 매트릭스와 길이가 어긋나면(있어서는 안 되는 상태) 재구축한다.

        정상 경로에선 len 비교 한 번으로 끝난다. 마스크는 매트릭스의 파생 상태라
        갈라지면 '변경점만 보기'가 잘못된 행을 숨길 수 있어, 느리더라도 맞는 답을
        내도록 복구한다(같은 길이로 갈라진 경우는 못 잡는다 — 그래서 변형은
        _set_matrix_cell 한 곳으로 묶는다).
        """
        if len(self._row_masks) != len(self._diff_matrix):
            self._row_masks = row_change_masks(self._diff_matrix)
        return self._row_masks

    def _set_matrix_cell(self, r: int, c: int, cell: tuple) -> None:
        """_diff_matrix 의 **유일한** 변형 경로 — 행 마스크를 함께 갱신한다.

        여기를 우회해 _diff_matrix[r][c] 에 직접 대입하면 마스크가 낡아 '변경점만
        보기'가 잘못된 행을 숨기거나 상태바 변경 셀 수가 어긋난다.
        """
        masks = self._row_masks_checked()
        self._drop_stops()
        self._diff_matrix[r][c] = cell
        bit = 1 << c
        if cell[0] != STATUS_SAME:
            masks[r] |= bit
        else:
            masks[r] &= ~bit

    def _count_changed(self) -> int:
        return count_changed_masked(self._row_masks_checked(), self._keep_mask())

    def _sides_with_staged(self) -> list:
        """병합 준비된 셀이 **쓰일 파일** 쪽 목록. b_to_a → A 파일, a_to_b → B 파일.

        저장 버튼의 활성 상태와 Ctrl+S 가 같은 판정을 봐야 한다 — 따로 계산하면
        버튼은 꺼져 있는데 단축키는 저장하는(또는 그 반대) 어긋남이 생긴다.
        """
        out = []
        # 떠나 둔 시트의 준비도 — 저장은 그 시트들도 함께 쓴다(3파일과 같다).
        dirs = set(self._staged.values())
        for snap in self._sheet_cache.values():
            dirs.update(snap["staged"].values())
        # 저장으로 파일이 바뀌어 '다시 찾을 것'으로 옮긴 시트의 남은 준비도 — 닫을 때 묻는 준비(pending_cells)와
        # 같은 것을 센다. 3파일도 다른 대상의 결정은 저장 버튼이 켜진 채 남는다(검수 보완 F1).
        for carry in self._sheet_carry.values():
            dirs.update(d for _i, d in carry["staged"])
        if DIR_B2A in dirs:
            out.append("a")
        if DIR_A2B in dirs:
            out.append("b")
        return out

    def _set_save_btn_state(self, enabled: bool = True):
        # 저장 중엔 켜지 않는다 — 준비(Alt+→)가 버튼을 다시 켜서 두 번째 저장이 겹쳐 돌았다(검토 실측).
        enabled = enabled and not getattr(self, "_save_in_flight", False)
        sides = self._sides_with_staged()
        has_a, has_b = "a" in sides, "b" in sides

        # JSON/uasset 등 비-xlsx 파일은 저장 미지원 → 버튼 강제 비활성화 + 툴팁 안내
        self.panel_a.save_btn.setEnabled(enabled and has_a and self._savable_format("a"))
        self.panel_b.save_btn.setEnabled(enabled and has_b and self._savable_format("b"))
        self._set_save_tips()

    def _savable_format(self, side: str) -> bool:
        path = self.panels[side].get_path()
        return (not path) or os.path.splitext(path)[1].lower() in SAVABLE_EXTS

    def _set_save_tips(self):
        for side, panel in self.panels.items():
            if not self._savable_format(side):
                tip = "비교만 지원하는 형식입니다. 저장은 Excel 파일(.xlsx, .xlsm)만 지원합니다."
            else:
                tip = "파일 저장" + (f"\n{merge_notes.READ_ONLY_HINT}" if self._read_only[side] else "")
            panel.save_btn.setToolTip(tip)

    def refresh_read_only(self):
        """두 파일의 쓰기 속성을 다시 보고 제목 옆 표시와 저장 버튼 툴팁을 맞춘다 — 비교를 열 때·F5·
        저장 뒤, 그리고 MainWindow 가 창이 다시 활성화되거나 이 탭이 앞에 올 때(P4V 에서 체크아웃하고
        돌아오면 바로 풀린다). 저장 버튼·병합 준비는 막지 않는다."""
        self._read_only = {side: panel.refresh_read_only() for side, panel in self.panels.items()}
        self._set_save_tips()

    def _on_file_loaded(self, side: str, path: str):
        add_path_history(side, path)
        for p in self.panels.values():
            p.accept_typed()                 # 두 칸에 경로를 적고 한 칸에서만 Enter 를 눌러도 둘 다 연다
        either = bool(self.panel_a.get_path()) or bool(self.panel_b.get_path())
        self.refresh_btn.setEnabled(either)
        # 시트 탭을 먼저 재구성해 self._current_sheet를 확정한 뒤 비교/미리보기 실행.
        self._rebuild_sheet_tabs()
        both = bool(self.panel_a.get_path()) and bool(self.panel_b.get_path())
        if both:
            self._run_compare()
        else:
            self._preview_only(side, path)

    def _set_buttons_enabled(self, enabled: bool):
        has_diff = enabled and bool(self._diff_matrix)
        self.diff_only_btn.setEnabled(has_diff)
        self.formula_btn.setEnabled(has_diff and self._formula_formats())
        self.prev_diff_btn.setEnabled(has_diff)
        self.next_diff_btn.setEnabled(has_diff)
        # 저장하는 동안 한 칸을 비우면 저장이 끝날 때 파일 하나만 보고 있다 — 그 표에서도 찾는다
        alone = enabled and not self._compared_paths and any(self._preview_data.values())
        self._set_find_enabled(bool(has_diff or alone))
        self._set_save_btn_state(enabled)

    def _set_find_enabled(self, enabled: bool):
        if not enabled and self.window().focusWidget() is self.find_edit:     # hasFocus 는 다른 프로그램이 앞이면 False
            self.panel_a.table.setFocus()    # 끄면 Qt 가 다음 칸(경로칸)으로 옮기고 경로를 모두 선택한다 — 이어 친 글자가 덮는다
        for w in (self.find_edit, self.find_case_btn, self.find_word_btn,
                  self.find_prev_btn, self.find_next_btn):
            w.setEnabled(enabled)
