"""폴더 비교 뷰 — Beyond Compare 스타일 좌/우 파일 목록 탭 위젯.

좌(A)·우(B) 두 개의 트리를 **동일한 노드 구조**로 빌드해 행을 정렬한다.
한쪽에만 있는 파일은 반대쪽 같은 행에 빈 placeholder로 채워 항상 좌우가 맞는다.
파일 상태(동일/변경/A만/B만)는 배경색으로 구분하고, 파일을 더블클릭(또는 Enter)하면
open_file_pair 시그널로 그 파일 쌍의 diff 탭 열기를 요청한다.

스크롤·확장/축소·선택은 A↔B 트리가 연동된다(구조가 동일하므로 인덱스로 미러).
"""
import os
from collections import namedtuple

from PyQt5.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout, QPushButton, QLabel, QLineEdit,
    QSplitter, QTreeWidget, QTreeWidgetItem, QFileDialog, QAbstractItemView,
    QFrame, QStyle, QShortcut, QStyledItemDelegate, QStyleOptionViewItem,
    QMenu, QMessageBox,
)
from PyQt5.QtCore import Qt, pyqtSignal, QSize, QItemSelectionModel, QThread
from PyQt5.QtGui import QBrush, QKeySequence

from .folder_compare import (
    summarize, SAME, VALUES_SAME, MODIFIED, ONLY_A, ONLY_B,
)
from . import file_errors
from .workers import FolderScanWorker, FolderMergeWorker
from .constants import DIR_A2B, DIR_B2A
from .theme import (
    APP_QSS, ui_font, FOLDER_STATUS_COLORS, DIFF_COLORS, MENU_QSS,
    DROP_HIGHLIGHT_QSS, force_active_highlight,
)
from .prefs import add_path_history
from .widgets import PathHistoryDropdown, _extract_folder_path, draw_diagonal_hatch
from .compare_toolbar import build_find_box, add_legend

_ROLE_PAIR = Qt.UserRole         # 이 항목의 (item_a, item_b) 쌍 인덱스 → self._pairs
_ROLE_ENTRY = Qt.UserRole + 1    # 파일이면 self._entries 인덱스, 폴더/빈칸이면 -1
_ROLE_PLACEHOLDER = Qt.UserRole + 2   # 반대쪽에만 있는 파일의 빈 칸(대각선 해치) 표시

# 병합 준비 하나 — 준비할 때 화면에 보이던 파일 쌍(없는 쪽은 "")을 함께 적는다. 다시 스캔한 뒤나 복사
# 직전에 쌍이 달라졌으면(한쪽이 없어짐 · 없던 쪽에 생김) 사용자가 고른 병합이 아니므로 복사하지 않는다.
Staged = namedtuple("Staged", "direction path_a path_b rel_path")
_MERGING_MSG = "파일을 복사하는 중입니다. 완료된 후 다시 시도하세요."


def _entry_key(entry) -> str:
    """준비를 기억하는 열쇠 = 비교가 파일을 맞추는 열쇠(scan_folder 의 rel_key)와 같다."""
    return entry.rel_path.lower()


def _same_path(a: str, b: str) -> bool:
    return os.path.normcase(a) == os.path.normcase(b)


class _HatchDelegate(QStyledItemDelegate):
    """placeholder(반대쪽에만 있는 파일의 빈 칸) 항목에 대각선 해치를 그린다."""

    def paint(self, painter, option, index):
        if index.data(_ROLE_PLACEHOLDER):
            opt = QStyleOptionViewItem(option)
            self.initStyleOption(opt, index)
            widget = opt.widget
            style = widget.style() if widget is not None else QApplication.style()
            opt.text = ""
            style.drawControl(QStyle.CE_ItemViewItem, opt, painter, widget)
            draw_diagonal_hatch(painter, opt.rect)
            return
        super().paint(painter, option, index)


class _FolderDropLineEdit(QLineEdit):
    """폴더를 드롭하면 folder_dropped(경로)를 방출하는 경로 입력란(편집 가능)."""
    folder_dropped = pyqtSignal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)
        self.setPlaceholderText("폴더 경로를 입력하거나 끌어다 놓으세요")

    def dragEnterEvent(self, event):
        if _extract_folder_path(event.mimeData()):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragMoveEvent(self, event):
        if _extract_folder_path(event.mimeData()):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event):
        p = _extract_folder_path(event.mimeData())
        if p:
            self.folder_dropped.emit(p)
            event.acceptProposedAction()


class _FolderDropPanel(QWidget):
    """폴더 비교 한 쪽(A/B) 패널 컨테이너 — 패널 어디에 폴더를 떨궈도 등록되게 한다.
    (파일 비교의 FilePanel처럼 패널 전체가 드롭 대상. 이전엔 좁은 경로칸만 받아, 넓은
    트리 영역에 드롭하면 무반응이라 '반대 패널 등록 불가'처럼 보였다.)"""
    folder_dropped = pyqtSignal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)

    def dragEnterEvent(self, event):
        if _extract_folder_path(event.mimeData()):
            event.acceptProposedAction()
            self.setStyleSheet(DROP_HIGHLIGHT_QSS)
        else:
            event.ignore()

    def dragMoveEvent(self, event):
        if _extract_folder_path(event.mimeData()):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragLeaveEvent(self, _event):
        self.setStyleSheet("")

    def dropEvent(self, event):
        self.setStyleSheet("")
        p = _extract_folder_path(event.mimeData())
        if p:
            self.folder_dropped.emit(p)
            event.acceptProposedAction()


class _FolderTree(QTreeWidget):
    """Enter 시 '선택된 모든 파일'을 열도록 신호를 낸다.
    (기본 itemActivated는 현재 항목 1개만 열어, 다중 선택 Enter가 마지막 1개만 열리던 문제 해결)"""
    enter_pressed = pyqtSignal()

    def keyPressEvent(self, event):
        if event.key() in (Qt.Key_Return, Qt.Key_Enter):
            self.enter_pressed.emit()
            event.accept()
            return
        super().keyPressEvent(event)


class _Node:
    """폴더 트리 노드 — 파일이면 entry_index로 FolderEntry를 가리킨다."""
    __slots__ = ("name", "is_file", "entry_index", "children")

    def __init__(self, name: str, is_file: bool = False, entry_index: int = -1):
        self.name = name
        self.is_file = is_file
        self.entry_index = entry_index
        self.children: dict = {}   # name → _Node (삽입 순서 = 정렬 순서)


def _build_node_tree(entries: list) -> _Node:
    """정렬된 FolderEntry 리스트를 폴더/파일 트리로 그룹핑."""
    root = _Node("")
    for idx, e in enumerate(entries):
        parts = e.rel_path.split("/")
        node = root
        for i, part in enumerate(parts):
            is_file = (i == len(parts) - 1)
            if part not in node.children:
                node.children[part] = _Node(
                    part, is_file=is_file, entry_index=idx if is_file else -1)
            node = node.children[part]
    return root


class FolderCompareView(QWidget):
    # (path_a, path_b, title) — 파일 쌍 diff 탭 열기 요청. 한쪽만 있으면 미리보기.
    open_file_pair = pyqtSignal(str, str, str)
    title_changed = pyqtSignal()
    # 폴더 병합으로 덮어쓴 파일들(절대 경로) — MainWindow 가 그 파일을 연 파일 비교 탭에 알린다(folder-04)
    files_written = pyqtSignal(list)

    def __init__(self, status_bar, parent=None):
        super().__init__(parent)
        self.status = status_bar
        self._root_a = ""
        self._root_b = ""
        self._entries: list = []          # list[FolderEntry]
        self._pairs: list = []            # list[(item_a, item_b)]
        self._row_of: dict = {}           # self._entries 인덱스 → (item_a, item_b)
        # 병합 준비 {_entry_key: Staged}. 목록 순번으로 기억하면 다시 스캔한 사이 순번이 밀려 다른 파일을
        # 덮어쓴다 — 스캔을 건너 살아야 하는 것은 모두 경로로 기억한다.
        self._staged_files: dict = {}
        self._listed_roots = None         # 지금 목록을 만든 (A, B) 폴더. 폴더를 바꿔 스캔 중이면 다르다
        self._scan_note = ""              # 이번 스캔에서 준비를 푼 파일 안내(요약 문구에 덧붙인다)
        self._unread_note = ""            # 이번 스캔에서 읽지 못한 파일 · 폴더 안내(〃)
        self._merging = False             # 병합 실행(복사)이 도는 중
        self._merged_files: set = set()   # 병합 완료된 rel_path (연파랑 표시 + 필터 유지)
        self._diff_only = True            # 폴더 비교 기본: 변경점만 보기 ON
        self._syncing = False             # 선택/확장 미러 재귀 방지
        self._syncing_scroll = False      # 스크롤 미러 재귀 방지
        self._scan_worker = None          # 백그라운드 폴더 스캔 워커
        self._merge_worker = None         # 백그라운드 폴더 병합(복사) 워커
        self._scan_token = 0              # 낡은 스캔 결과 방어 토큰
        self._listed_token = 0            # 지금 목록을 만든 스캔
        self._note_msg = ""               # 값 외 차이를 확인하는 동안 쓴 문구 — 그대로일 때만 다음 문구로 바꾼다
        self._noting = False              # 값 외 차이를 확인하는 중
        self._build_ui()
        self.setStyleSheet(APP_QSS)
        find_sc = QShortcut(QKeySequence("Ctrl+F"), self)
        find_sc.setContext(Qt.WidgetWithChildrenShortcut)
        find_sc.activated.connect(self._focus_find)

    # ── UI ─────────────────────────────────────────────────────────────────────

    def _build_ui(self):
        # 파일 비교 뷰(DiffView + FilePanel)와 동일한 위치·구조:
        # 상단 툴바 + 좌/우 패널(제목·경로칸·구분선·리스트).
        root = QVBoxLayout(self)
        root.setContentsMargins(8, 8, 8, 8)
        root.setSpacing(6)

        # ── 상단 툴바 (DiffView 툴바와 동일 위치) ──
        toolbar = QHBoxLayout()
        self.diff_only_btn = QPushButton("변경점만 보기")
        self.diff_only_btn.setObjectName("toggle_btn")
        self.diff_only_btn.setCheckable(True)
        self.diff_only_btn.setFixedHeight(36)
        self.diff_only_btn.setFont(ui_font(10))
        self.diff_only_btn.setEnabled(False)   # A/B 폴더 모두 등록되면 활성화
        self.diff_only_btn.setToolTip("동일한 파일을 숨기고 변경 · 값 외 차이 · 한쪽에만 있는 파일만 표시합니다")
        self.diff_only_btn.toggled.connect(self._on_diff_only_toggled)
        toolbar.addWidget(self.diff_only_btn)

        self.refresh_btn = QPushButton("새로고침")
        self.refresh_btn.setFixedHeight(36)
        self.refresh_btn.setFont(ui_font(10))
        self.refresh_btn.setEnabled(False)
        self.refresh_btn.setToolTip("폴더를 다시 검색하여 목록을 새로 고칩니다")
        self.refresh_btn.clicked.connect(self._on_refresh)
        toolbar.addWidget(self.refresh_btn)

        # 이전/다음 변경 파일 이동 (파일 비교와 동일)
        self.prev_change_btn = QPushButton("◀ 이전 변경")
        self.prev_change_btn.setFixedHeight(36)
        self.prev_change_btn.setFont(ui_font(10))
        self.prev_change_btn.setEnabled(False)
        self.prev_change_btn.setToolTip("이전 변경 파일로 이동")
        self.prev_change_btn.clicked.connect(lambda: self._goto_change(-1))
        toolbar.addWidget(self.prev_change_btn)

        self.next_change_btn = QPushButton("다음 변경 ▶")
        self.next_change_btn.setFixedHeight(36)
        self.next_change_btn.setFont(ui_font(10))
        self.next_change_btn.setEnabled(False)
        self.next_change_btn.setToolTip("다음 변경 파일로 이동")
        self.next_change_btn.clicked.connect(lambda: self._goto_change(+1))
        toolbar.addWidget(self.next_change_btn)

        # 찾기 (파일명 검색) — 공용 구성. 폴더뷰는 '전체 단어' 토글 없음(with_word=False).
        toolbar.addSpacing(16)
        toolbar.addLayout(build_find_box(
            self, "파일명 찾기 (Ctrl+F)", self._goto_find,
            "파일 경로 검색 (다음: Enter, 이전: Shift+Enter)",
            with_word=False), 1)

        toolbar.addStretch()
        # 범례 (공용) — 신규/삭제(연두) · 변경(노랑) · 값 외 차이(연갈색) · 준비(주황) · 병합(연파랑)
        add_legend(toolbar, [
            ("신규/삭제", FOLDER_STATUS_COLORS["only_a"]),
            ("변경", FOLDER_STATUS_COLORS["modified"]),
            ("값 외 차이", FOLDER_STATUS_COLORS["values_same"]),
            ("준비", DIFF_COLORS["staged"]),
            ("병합", DIFF_COLORS["merged"]),
        ])
        root.addLayout(toolbar)

        # ── 좌/우 패널 (FilePanel과 동형) ──
        splitter = QSplitter(Qt.Horizontal)
        panel_a = self._make_side_panel("a", "A 폴더 (원본)")
        panel_b = self._make_side_panel("b", "B 폴더 (비교)")
        splitter.addWidget(panel_a)
        splitter.addWidget(panel_b)
        splitter.setSizes([700, 700])
        root.addWidget(splitter, 1)

        # ── 동기화 배선 (두 트리 생성 후) ──
        self.tree_a.verticalScrollBar().valueChanged.connect(
            lambda v: self._sync_scroll(self.tree_b, v))
        self.tree_b.verticalScrollBar().valueChanged.connect(
            lambda v: self._sync_scroll(self.tree_a, v))
        for src, dst in ((self.tree_a, self.tree_b), (self.tree_b, self.tree_a)):
            src.itemSelectionChanged.connect(
                lambda s=src, d=dst: self._sync_selection(s, d))
            src.itemExpanded.connect(lambda it: self._mirror_expand(it, True))
            src.itemCollapsed.connect(lambda it: self._mirror_expand(it, False))
            src.itemActivated.connect(self._on_item_activated)

        # 기본 '변경점만 보기' ON — 트리 생성·배선 후 설정해야 _apply_filter가 안전.
        self.diff_only_btn.setChecked(True)

    def _make_side_panel(self, side: str, title: str) -> QWidget:
        """FilePanel과 동형의 한 쪽(A/B) 패널: 제목·경로칸·구분선·리스트.
        패널 전체가 폴더 드롭 대상(경로칸/트리 어디에 떨궈도 등록)."""
        w = _FolderDropPanel()
        w.folder_dropped.connect(lambda p, s=side: self._on_folder_chosen(s, p))
        lay = QVBoxLayout(w)
        lay.setContentsMargins(4, 4, 4, 4)
        lay.setSpacing(4)

        header = QHBoxLayout()
        title_lbl = QLabel(title)
        title_lbl.setFont(ui_font(10, bold=True))
        header.addWidget(title_lbl)
        hint = QLabel("  폴더를 여기에 끌어다 놓으세요")
        hint.setStyleSheet("color: #888; font-size: 9pt;")
        hint.setFont(ui_font(9))
        header.addWidget(hint)
        header.addStretch()
        lay.addLayout(header)

        path_row = QHBoxLayout()
        pe = _FolderDropLineEdit()
        pe.setFont(ui_font(10))
        pe.folder_dropped.connect(lambda p, s=side: self._on_folder_chosen(s, p))
        pe.returnPressed.connect(lambda s=side, e=pe: self._on_path_entered(s, e))
        # ▼ 최근에 연 경로 — 이 화면은 폴더만 다룬다
        hist = PathHistoryDropdown(pe, side, lambda p, s=side, e=pe: self._on_history_pick(s, e, p),
                                   want=("dir",))
        browse_btn = QPushButton()
        browse_btn.setIcon(self.style().standardIcon(QStyle.SP_DirOpenIcon))
        browse_btn.setFixedSize(32, 32)
        browse_btn.setIconSize(QSize(18, 18))
        browse_btn.setToolTip("폴더 찾아보기")
        browse_btn.clicked.connect(lambda _=False, s=side: self._browse(s))

        # 이 폴더로 병합 실행(파일 비교의 저장 버튼처럼 각 패널에 1개) — 주황 강조.
        merge_btn = QPushButton()
        merge_btn.setObjectName("save_btn")
        merge_btn.setIcon(self.style().standardIcon(QStyle.SP_DialogSaveButton))
        merge_btn.setFixedSize(32, 32)
        merge_btn.setIconSize(QSize(18, 18))
        merge_btn.setEnabled(False)
        merge_btn.setToolTip(f"{side.upper()} 폴더로 병합 준비된 파일을 복사합니다")
        merge_btn.clicked.connect(lambda _=False, s=side: self._merge_execute(s))

        path_row.addWidget(pe)
        path_row.addWidget(browse_btn)
        path_row.addWidget(merge_btn)
        lay.addLayout(path_row)

        line = QFrame()
        line.setFrameShape(QFrame.HLine)
        line.setFrameShadow(QFrame.Sunken)
        lay.addWidget(line)

        tree = self._make_tree()
        lay.addWidget(tree)

        if side == "a":
            self.path_a = pe
            self.tree_a = tree
            self.merge_btn_a = merge_btn
            self.history_a = hist
        else:
            self.path_b = pe
            self.tree_b = tree
            self.merge_btn_b = merge_btn
            self.history_b = hist
        return w

    def _make_tree(self) -> QTreeWidget:
        t = _FolderTree()
        t.setObjectName("folder_tree")
        t.setColumnCount(1)
        t.setHeaderHidden(True)   # 제목은 패널 헤더가 담당
        t.setSelectionMode(QAbstractItemView.ExtendedSelection)   # 다중 선택(병합 일괄)
        t.setUniformRowHeights(True)   # 좌우 스크롤 값 1:1 정렬을 위해
        t.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
        t.setFont(ui_font(10))
        # 포커스 없는 반대쪽 트리도 선택색이 회색으로 흐려지지 않고 파랑 유지
        force_active_highlight(t)
        t.setItemDelegate(_HatchDelegate(t))   # placeholder 칸에 대각선 해치
        t.setContextMenuPolicy(Qt.CustomContextMenu)
        t.customContextMenuRequested.connect(
            lambda pos, tr=t: self._show_merge_menu(tr, pos))
        t.enter_pressed.connect(lambda tr=t: self._open_selected(tr))
        return t

    # ── 폴더 지정 ──────────────────────────────────────────────────────────────

    def _browse(self, side: str):
        start = self._root_a or self._root_b or ""
        d = QFileDialog.getExistingDirectory(
            self, f"{side.upper()} 폴더 선택", start)
        if d:
            self._on_folder_chosen(side, d)

    def _refuse_while_merging(self) -> bool:
        """병합 실행이 도는 동안이면 이유를 알리고 True — 복사할 목록은 이미 정해졌고, 끝나면 다시
        스캔하므로 그 사이 바꾼 준비·폴더는 화면과 실제가 어긋난다."""
        if self._merging:
            self.status.showMessage(_MERGING_MSG)
        return self._merging

    def _on_folder_chosen(self, side: str, path: str):
        if self._refuse_while_merging():
            self.path_a.setText(self._root_a)
            self.path_b.setText(self._root_b)
            return
        self._set_side(side, path)
        self._rescan()

    def _on_history_pick(self, side: str, edit, path: str):
        edit.setText(path)
        self._on_path_entered(side, edit)

    def _on_path_entered(self, side: str, edit):
        """경로칸에 직접 입력한 폴더 경로 로드 (Enter). 열 수 없으면 이유를 알리고 그대로 둔다."""
        p = edit.text().strip().strip('"')
        if not p:
            return
        failure = file_errors.folder_failure(p)
        if failure:
            QMessageBox.warning(self, "알림", failure)
        else:
            self._on_folder_chosen(side, p)

    def _on_refresh(self):
        """새로고침 버튼 — 병합 완료 표시(연파랑)까지 초기화하고 다시 스캔."""
        if self._refuse_while_merging():
            return
        self._merged_files = set()
        self._rescan()

    def _set_side(self, side: str, path: str):
        path = os.path.abspath(path)
        if os.path.isdir(path):
            add_path_history(side, path)
        # 폴더가 바뀌면 이전 병합 완료 표시는 의미가 없으므로 초기화.
        self._merged_files = set()
        if side == "a":
            self._root_a = path
            self.path_a.setText(path)
        else:
            self._root_b = path
            self.path_b.setText(path)

    # ── 스캔 & 트리 빌드 ─────────────────────────────────────────────────────────

    def _rescan(self, after=None, keep_staged=False):
        self._scan_note = ""
        if not keep_staged and self._staged_files:
            dropped, self._staged_files = list(self._staged_files), {}
            self._restyle_keys(dropped)   # 스캔이 끝날 때까지 주황으로 남아 준비가 있는 듯 보이지 않게
        self._update_merge_btn()
        # 버튼 상태: 변경점만 보기는 A/B 모두 등록 시, 새로고침은 하나라도 등록 시.
        self.diff_only_btn.setEnabled(bool(self._root_a) and bool(self._root_b))
        self.refresh_btn.setEnabled(bool(self._root_a) or bool(self._root_b))
        if not self._root_a and not self._root_b:
            self._set_nav_enabled(False)
            if after:
                after()
            return
        # 백그라운드 스캔 — UI가 얼지 않도록. 최신 스캔만 반영(토큰).
        self._scan_token += 1
        token = self._scan_token
        self._noting = False
        roots = (self._root_a, self._root_b)
        self._say("폴더를 비교하는 중...")
        self._progress(0, 0)
        # 뷰의 자식으로 둔다 — 스캔이 겹치면 _scan_worker 가 새 워커로 바뀌는데, 앞 워커의 참조가 그것뿐이면
        # 스레드가 끝나기 전에 파괴돼 앱이 죽었다. 자식은 finished 의 deleteLater 까지 살아 있다.
        self._stop_scans()
        w = FolderScanWorker(self._root_a, self._root_b)
        w.setParent(self)

        def current(slot, t=token):
            return lambda *args: slot(*args) if t == self._scan_token else None
        w.done.connect(lambda es, t=token, cb=after, rt=roots: self._on_scan_done(es, t, cb, rt))
        w.refined.connect(lambda ix, t=token: self._on_scan_refined(ix, t))
        w.noted.connect(current(self._on_scan_noted))
        w.progress.connect(current(self._on_scan_progress))
        w.refine_progress.connect(current(self._on_refine_progress))
        w.note_progress.connect(current(self._on_note_progress))
        w.error.connect(lambda m, t=token: self._on_scan_error(m, t))
        w.finished.connect(w.deleteLater)
        self._scan_worker = w
        w.start()

    def _stop_scans(self):
        """도는 스캔을 그만두게 한다 — 두면 버릴 결과를 계속 계산하고, 닫을 때는 끝까지 기다린다."""
        for w in self.findChildren(FolderScanWorker):
            w.requestInterruption()

    # ── 상태바 ────────────────────────────────────────────────────────────────

    def _say(self, msg: str):
        self.status.showMessage(msg)

    def _progress(self, done: int, total: int):
        self.status.set_progress(done, total, owner=self)

    def _end_progress(self):
        self.status.end_progress(owner=self)

    def _on_scan_progress(self, done: int, total: int):
        self._say(f"폴더를 비교하는 중... {done:,}/{total:,}")
        self._progress(done, total)

    def _on_refine_progress(self, done: int, total: int):
        """2단계(내용 비교) 진행 — 목록은 이미 보이므로 상태바만 갱신한다."""
        self._say(f"변경 내용을 확인하는 중... {done:,}/{total:,}")
        self._progress(done, total)

    def _on_note_progress(self, done: int, total: int):
        """3단계(값 외 차이) 진행 — 값의 판정은 이미 끝나 목록을 쓸 수 있다. 그동안 다른 안내가 떴으면 덮지 않는다."""
        if done < total:
            msg = f"값 외 차이를 확인하는 중... {done:,}/{total:,}"
        else:
            msg = self._scan_summary_message()
        self._noting = done < total
        if self._merging:                    # 막대는 복사의 진행률이다
            return
        if self._noting:
            self._progress(done, total)
        else:
            self._end_progress()
        if self.status.currentMessage() == self._note_msg:
            self._say(msg)
            self._note_msg = msg

    def _on_scan_error(self, msg, token):
        if token != self._scan_token:
            return
        self._noting = False
        self._end_progress()
        if self._listed_token != token:      # 2단계(내용 비교)의 오류면 이번 목록은 그대로 쓴다
            self._entries = []               # 옛 목록을 두면 없어진 폴더로 병합을 준비할 수 있다
            self._listed_roots = (self._root_a, self._root_b)
            self._drop_changed_staged()
            self._set_nav_enabled(False)
            self._populate_trees()
        self._say(msg.line + self._scan_note)
        self.title_changed.emit()

    def _on_scan_done(self, entries, token, after=None, roots=None):
        # 더 새 스캔이 시작됐으면(낡은 결과) 무시 — 낡은 after 콜백도 폐기.
        if token != self._scan_token:
            return
        self._end_progress()
        self._entries = entries
        self._listed_roots = roots or (self._root_a, self._root_b)
        self._listed_token = token
        self._unread_note = self._note_unread(getattr(self._scan_worker, "unread", ()))
        self._drop_changed_staged()
        self._set_nav_enabled(bool(self._entries))
        self._populate_trees()
        self._say(self._scan_summary_message())
        self.title_changed.emit()
        if after:
            after()

    def _scan_summary_message(self) -> str:
        c = summarize(self._entries)
        noted = f"값 외 차이 {c[VALUES_SAME]} · " if c[VALUES_SAME] else ""
        return (f"폴더 비교 완료: 동일 {c[SAME]} · {noted}변경 {c[MODIFIED]} · "
                f"A에만 있음 {c[ONLY_A]} · B에만 있음 {c[ONLY_B]}  (전체 파일 {len(self._entries)}개)"
                + self._unread_note + self._scan_note)

    def _note_unread(self, folders) -> str:
        files = [e.rel_path for e in self._entries if e.error]
        out = ""
        if files:
            out += f"  | ⚠ 읽지 못한 파일 {len(files)}개(변경으로 표시): {self._names(files)}"
        if folders:
            out += f"  | ⚠ 열지 못한 폴더 {len(folders)}개(파일 목록에서 제외): {self._names(folders)}"
        return out

    def _drop_changed_staged(self):
        """새 목록에 준비 당시의 파일 쌍이 그대로 없는 준비를 푼다. 스캔 중에 건 준비도 여기서 거른다.

        값이 같아진(동일) 파일의 준비는 둔다 — 복사해도 내용이 그대로고, 파일 탭에서 저장할 때마다
        준비가 풀리면 안 된다. 병합이 도는 중에 온 결과로는 거르지 않는다(새로 복사되는 파일이 '생긴
        파일'로 보인다) — 끝나면 다시 스캔한다."""
        if self._merging:
            return
        by_key = {_entry_key(e): e for e in self._entries}
        gone = []
        for key, st in list(self._staged_files.items()):
            e = by_key.get(key)
            if e is None or not (_same_path(e.path_a, st.path_a)
                                 and _same_path(e.path_b, st.path_b)):
                del self._staged_files[key]
                gone.append(st.rel_path)
        if gone:
            self._scan_note = (f"  | ⚠ 추가되거나 삭제된 파일 {len(gone)}개의 병합 준비 "
                               f"해제됨: {self._names(gone)}")
        self._update_merge_btn()

    @staticmethod
    def _names(rels, limit=3) -> str:
        return ", ".join(rels[:limit]) + (" …" if len(rels) > limit else "")

    def _on_scan_refined(self, indices, token):
        """2단계 결과 반영 — 바이트만 다르고 값은 같은 항목을 MODIFIED → SAME 으로 정정하고, 읽지 못한 파일을 알린다.

        정정 방향이 한쪽(좁히는 방향)뿐이라 1단계 목록으로 먼저 작업해도 안전하다.
        정정이 없으면 트리를 다시 만들지 않는다(대형 폴더에서 헛일 방지)."""
        if token != self._scan_token:
            return   # 더 새 스캔이 시작됨 — 낡은 결과 폐기
        self._end_progress()
        fixed = 0
        for i in indices or ():
            if 0 <= i < len(self._entries) and self._entries[i].status == MODIFIED:
                self._entries[i].status = SAME
                fixed += 1
        if fixed:
            self._populate_trees()
            self.title_changed.emit()
        self._restyle_keys(_entry_key(e) for e in self._entries if e.error)
        self._unread_note = self._note_unread(getattr(self._scan_worker, "unread", ()))
        self._note_msg = self._scan_summary_message()
        self._say(self._note_msg)

    def _on_scan_noted(self, i: int, notes):
        """3단계 결과 하나 — 값이 같은 파일에 값 외 차이가 있다. 트리를 다시 만들지 않아 선택과 스크롤이 남는다."""
        entry = self._entries[i]
        entry.status, entry.notes = VALUES_SAME, notes
        self._restyle_entry(i)
        for item in self._pair_for_entry(i):
            while item is not None:                    # '변경점만 보기' 로 숨은 행과 그 폴더를 다시 보인다
                item.setHidden(False)
                item = item.parent()

    def _populate_trees(self):
        self.tree_a.clear()
        self.tree_b.clear()
        self._pairs, self._row_of = [], {}
        node_root = _build_node_tree(self._entries)
        self._add_children(
            node_root,
            self.tree_a.invisibleRootItem(),
            self.tree_b.invisibleRootItem(),
        )
        # expandAll이 itemExpanded 폭풍을 일으키지 않도록 미러 가드.
        self._syncing = True
        try:
            self.tree_a.expandAll()
            self.tree_b.expandAll()
        finally:
            self._syncing = False
        # 병합 준비(주황)는 상태색으로 다시 칠하면 사라진다 — 준비는 살아 있는데 안 보여, 병합을 누르면
        # 보이지 않는 파일까지 덮어썼다(검수 보완 F2: 파일 탭 저장 뒤 다시 판정의 2단계가 트리를 다시 그림).
        self._restyle_keys(self._staged_files)
        self._apply_filter()

    def _restyle_keys(self, keys):
        """경로 열쇠들의 행을 지금 준비 상태대로 다시 칠한다."""
        keys = set(keys)
        if not keys:
            return
        for ia, ib in self._pairs:
            e = ia.data(0, _ROLE_ENTRY)
            if e >= 0 and _entry_key(self._entries[e]) in keys:
                self._restyle_entry(e, (ia, ib))

    def _add_children(self, node: _Node, parent_a, parent_b):
        for child in node.children.values():
            ia = QTreeWidgetItem(parent_a)
            ib = QTreeWidgetItem(parent_b)
            pair_idx = len(self._pairs)
            self._pairs.append((ia, ib))
            ia.setData(0, _ROLE_PAIR, pair_idx)
            ib.setData(0, _ROLE_PAIR, pair_idx)
            if child.is_file:
                e = self._entries[child.entry_index]
                ia.setData(0, _ROLE_ENTRY, child.entry_index)
                ib.setData(0, _ROLE_ENTRY, child.entry_index)
                self._row_of[child.entry_index] = (ia, ib)
                self._decorate_file(ia, child.name, e, "a")
                self._decorate_file(ib, child.name, e, "b")
            else:
                ia.setData(0, _ROLE_ENTRY, -1)
                ib.setData(0, _ROLE_ENTRY, -1)
                ia.setText(0, "📁 " + child.name)
                ib.setText(0, "📁 " + child.name)
                self._add_children(child, ia, ib)

    def _decorate_file(self, item, name: str, entry, side: str):
        present = entry.path_a if side == "a" else entry.path_b
        merged = entry.rel_path in self._merged_files
        item.setData(0, _ROLE_PLACEHOLDER, False)
        if present:
            item.setText(0, name)
            color = DIFF_COLORS["merged"] if merged else FOLDER_STATUS_COLORS[entry.status]
            item.setBackground(0, QBrush(color))
            more = (f"\n{entry.error}" if entry.error
                    else f"\n값 외 차이: {' · '.join(entry.notes)}" if entry.notes else "")
            item.setToolTip(0, present + more)
        elif merged:
            # 병합됨 표시(연파랑) — 반대쪽에 갓 복사돼 나타난 파일
            item.setText(0, name)
            item.setBackground(0, QBrush(DIFF_COLORS["merged"]))
        else:
            # 반대쪽에만 있는 파일 — 이쪽은 빈 placeholder(델리게이트가 대각선 해치)
            item.setText(0, "")
            item.setData(0, _ROLE_PLACEHOLDER, True)

    # ── 필터: 변경된 파일만 보기 ─────────────────────────────────────────────────

    def _on_diff_only_toggled(self, checked: bool):
        self._diff_only = checked
        self._apply_filter()

    def _apply_filter(self):
        for ia, ib in self._pairs:
            eidx = ia.data(0, _ROLE_ENTRY)
            if eidx is not None and eidx >= 0:
                e = self._entries[eidx]
                # 병합됨(연파랑) 파일은 동일이 됐어도 계속 표시 — 병합 결과 확인용.
                # 병합 준비(주황)한 파일도 — 파일 탭 저장으로 값이 같아져 숨으면, 보이지 않는 파일을
                # '폴더로 병합'이 통째로 덮어썼다(검수 보완 2회차 F2).
                hide = (self._diff_only and e.status == SAME
                        and e.rel_path not in self._merged_files
                        and _entry_key(e) not in self._staged_files)
                ia.setHidden(hide)
                ib.setHidden(hide)
        # 보이는 파일이 하나도 없는 폴더 노드는 숨김(양쪽 동일 구조라 각각 계산해도 일치).
        self._prune_empty_folders(self.tree_a.invisibleRootItem())
        self._prune_empty_folders(self.tree_b.invisibleRootItem())

    def _prune_empty_folders(self, item) -> bool:
        """item 하위에 보이는 '파일'이 하나라도 있으면 True. 빈 폴더는 숨긴다."""
        any_visible = False
        for i in range(item.childCount()):
            ch = item.child(i)
            eidx = ch.data(0, _ROLE_ENTRY)
            if eidx is not None and eidx >= 0:      # 파일
                if not ch.isHidden():
                    any_visible = True
            else:                                    # 폴더
                vis = self._prune_empty_folders(ch)
                ch.setHidden(not vis)
                if vis:
                    any_visible = True
        return any_visible

    # ── 동기화 ──────────────────────────────────────────────────────────────────

    def _sync_scroll(self, dst, value):
        if self._syncing_scroll:
            return
        self._syncing_scroll = True
        try:
            dst.verticalScrollBar().setValue(value)
        finally:
            self._syncing_scroll = False

    def _sync_selection(self, src, dst):
        if self._syncing:
            return
        self._syncing = True
        try:
            dst.clearSelection()
            partner_cur = None
            for it in src.selectedItems():
                pidx = it.data(0, _ROLE_PAIR)
                if pidx is None:
                    continue
                ia, ib = self._pairs[pidx]
                partner = ib if dst is self.tree_b else ia
                partner.setSelected(True)
                partner_cur = partner
            cur = src.currentItem()
            if cur is not None:
                pidx = cur.data(0, _ROLE_PAIR)
                if pidx is not None:
                    ia, ib = self._pairs[pidx]
                    partner_cur = ib if dst is self.tree_b else ia
            if partner_cur is not None:
                # NoUpdate: 현재 항목만 옮기고 선택은 건드리지 않음
                # (기본 setCurrentItem은 ClearAndSelect라 다중 선택이 1개로 붕괴됨).
                dst.setCurrentItem(partner_cur, 0, QItemSelectionModel.NoUpdate)
        finally:
            self._syncing = False

    def _mirror_expand(self, item, expanded: bool):
        if self._syncing:
            return
        self._syncing = True
        try:
            pidx = item.data(0, _ROLE_PAIR)
            if pidx is not None:
                ia, ib = self._pairs[pidx]
                for it in (ia, ib):
                    if it is not item:
                        it.setExpanded(expanded)
        finally:
            self._syncing = False

    # ── 열기 ────────────────────────────────────────────────────────────────────

    def _on_item_activated(self, item, _col):
        eidx = item.data(0, _ROLE_ENTRY)
        if eidx is None or eidx < 0:
            return   # 폴더/빈칸 — 무시(폴더는 기본 확장 동작)
        e = self._entries[eidx]
        self.open_file_pair.emit(e.path_a, e.path_b, e.rel_path)

    def _open_selected(self, tree):
        """Enter — 선택된 모든 파일을 각각 비교 탭으로 연다(중복은 MainWindow가 재사용)."""
        eidxs = self._selected_file_eidxs(tree)
        if not eidxs:
            return
        for eidx in eidxs:
            e = self._entries[eidx]
            self.open_file_pair.emit(e.path_a, e.path_b, e.rel_path)

    # ── 이전/다음 변경 이동 · 찾기 (파일 비교와 동일) ─────────────────────────────

    def _set_nav_enabled(self, enabled: bool):
        for w in (self.prev_change_btn, self.next_change_btn, self.find_edit,
                  self.find_case_btn, self.find_prev_btn, self.find_next_btn):
            w.setEnabled(enabled)

    def _changed_pairs(self):
        """변경(status != same)인 보이는 파일 pair 인덱스를 순서대로."""
        out = []
        for pidx, (ia, _ib) in enumerate(self._pairs):
            eidx = ia.data(0, _ROLE_ENTRY)
            if (eidx is not None and eidx >= 0 and not ia.isHidden()
                    and self._entries[eidx].status != SAME):
                out.append(pidx)
        return out

    def _current_pair(self) -> int:
        cur = self.tree_a.currentItem() or self.tree_b.currentItem()
        if cur is not None:
            p = cur.data(0, _ROLE_PAIR)
            if p is not None:
                return p
        return -1

    def _select_pair(self, pidx: int):
        ia, ib = self._pairs[pidx]
        self._syncing = True
        try:
            self.tree_a.setCurrentItem(ia)
            ia.setSelected(True)
            self.tree_b.setCurrentItem(ib)
            ib.setSelected(True)
            self.tree_a.scrollToItem(ia, QAbstractItemView.PositionAtCenter)
            self.tree_b.scrollToItem(ib, QAbstractItemView.PositionAtCenter)
        finally:
            self._syncing = False

    def _goto_change(self, direction: int):
        if not self._entries:
            return
        order = self._changed_pairs()
        if not order:
            if self._noting:                 # 아직 나올 수 있다 — 확인이 끝나면 이 문구를 요약으로 바꾼다
                self._note_msg = "변경된 파일이 없습니다. 값 외 차이를 확인하는 중입니다."
                self._say(self._note_msg)
            else:
                self._say("변경된 파일이 없습니다.")
            return
        cur = self._current_pair()
        if direction > 0:
            target = next((p for p in order if p > cur), None)
            if target is None:
                self.status.showMessage("마지막 변경 파일입니다.")
                return
        else:
            target = next((p for p in reversed(order) if p < cur), None)
            if target is None:
                self.status.showMessage("첫 변경 파일입니다.")
                return
        self._select_pair(target)
        self.tree_a.setFocus()

    def _focus_find(self):
        if self.find_edit.isEnabled():
            self.find_edit.setFocus()
            self.find_edit.selectAll()

    def _find_matches(self, term: str):
        ignore_case = self.find_case_btn.isChecked()
        needle = term.casefold() if ignore_case else term
        out = []
        for pidx, (ia, _ib) in enumerate(self._pairs):
            eidx = ia.data(0, _ROLE_ENTRY)
            if eidx is None or eidx < 0 or ia.isHidden():
                continue
            hay = self._entries[eidx].rel_path
            hay = hay.casefold() if ignore_case else hay
            if needle in hay:
                out.append(pidx)
        return out

    def _goto_find(self, direction: int):
        term = self.find_edit.text()
        if not term or not self._entries:
            return
        matches = self._find_matches(term)
        if not matches:
            self.status.showMessage(f'"{term}"과(와) 일치하는 항목이 없습니다.')
            return
        cur = self._current_pair()
        wrapped = ""
        if direction > 0:
            target = next((p for p in matches if p > cur), None)
            if target is None:
                target = matches[0]
                wrapped = "  | 처음부터 다시 검색함"
        else:
            target = next((p for p in reversed(matches) if p < cur), None)
            if target is None:
                target = matches[-1]
                wrapped = "  | 끝에서부터 다시 검색함"
        self._select_pair(target)
        idx = matches.index(target) + 1
        self.status.showMessage(f'찾기: "{term}" {idx}/{len(matches)}개 일치{wrapped}')

    # ── 병합(파일 복사): 우클릭 준비 → '병합 실행' ──────────────────────────────

    def _pair_for_entry(self, eidx: int):
        return self._row_of.get(eidx)

    def _selected_file_eidxs(self, tree) -> list:
        out = []
        for it in tree.selectedItems():
            e = it.data(0, _ROLE_ENTRY)
            if e is not None and e >= 0:
                out.append(e)
        return out

    def _show_merge_menu(self, tree, pos):
        item = tree.itemAt(pos)
        if item is None:
            return
        eidxs = self._selected_file_eidxs(tree)
        clicked = item.data(0, _ROLE_ENTRY)
        if clicked is not None and clicked >= 0 and clicked not in eidxs:
            eidxs = [clicked]
        eidxs = [e for e in eidxs if e is not None and e >= 0]
        if not eidxs or self._refuse_while_merging():
            return
        # 방향 유효성: A→B는 모든 대상이 A에 존재해야, B→A는 B에 존재해야.
        can_a2b = all(self._entries[e].path_a for e in eidxs)
        can_b2a = all(self._entries[e].path_b for e in eidxs)
        keys = [_entry_key(self._entries[e]) for e in eidxs]
        all_staged = all(k in self._staged_files for k in keys)
        has_staged = any(k in self._staged_files for k in keys)
        menu = QMenu(self)
        menu.setStyleSheet(MENU_QSS)
        if all_staged:
            # 이미 전부 병합 준비 상태 → 취소만 노출.
            act_a2b = act_b2a = None
            act_unstage = menu.addAction("병합 준비 취소")
        else:
            act_a2b = menu.addAction("A → B 병합 준비") if can_a2b else None
            act_b2a = menu.addAction("B → A 병합 준비") if can_b2a else None
            act_unstage = menu.addAction("병합 준비 취소") if has_staged else None
        if act_a2b is None and act_b2a is None and act_unstage is None:
            return
        chosen = menu.exec_(tree.viewport().mapToGlobal(pos))
        if chosen is None:
            return
        # 메뉴가 떠 있는 동안에도 스캔이 끝나 목록이 바뀔 수 있다 — 고른 파일을 경로로 다시 찾는다
        now = {_entry_key(e): i for i, e in enumerate(self._entries)}
        eidxs = [now[k] for k in keys if k in now]
        if chosen is act_a2b:
            self._stage_files(eidxs, DIR_A2B)
        elif chosen is act_b2a:
            self._stage_files(eidxs, DIR_B2A)
        elif chosen is act_unstage:
            self._unstage_files(eidxs)

    def _stage_files(self, eidxs, direction: str):
        if self._refuse_while_merging():
            return
        if self._listed_roots != (self._root_a, self._root_b):
            # 폴더를 바꿨는데 화면은 아직 앞 폴더의 목록이다
            self.status.showMessage("폴더 목록을 불러오는 중입니다. 완료된 후 다시 시도하세요.")
            return
        for e in eidxs:
            entry = self._entries[e]
            src = entry.path_a if direction == DIR_A2B else entry.path_b
            if not src:
                continue   # 해당 방향 소스 없음 — 건너뜀
            self._staged_files[_entry_key(entry)] = Staged(
                direction, entry.path_a, entry.path_b, entry.rel_path)
            self._restyle_entry(e)
        # 선택 해제 — 파란 선택색이 주황 준비색을 가리지 않도록(셀/파일 병합 준비와 동일).
        self._syncing = True
        try:
            self.tree_a.clearSelection()
            self.tree_b.clearSelection()
        finally:
            self._syncing = False
        self._update_merge_btn()
        self.status.showMessage(
            f"병합 준비: 파일 {len(self._staged_files)}개  | [병합 실행]을 클릭하면 복사됩니다.")

    def _unstage_files(self, eidxs):
        if self._refuse_while_merging():
            return
        for e in eidxs:
            if self._staged_files.pop(_entry_key(self._entries[e]), None) is not None:
                self._restyle_entry(e)
        self._update_merge_btn()

    def _restyle_entry(self, eidx: int, pair=None):
        pair = pair or self._pair_for_entry(eidx)
        if not pair:
            return
        ia, ib = pair
        entry = self._entries[eidx]
        staged = self._staged_files.get(_entry_key(entry))
        if staged is not None:
            arrow = "A → B" if staged.direction == DIR_A2B else "B → A"
            # 반대쪽(비어 있던) 패널에도 파일명을 노출 — 무엇이 복사될지 보이도록.
            for it in (ia, ib):
                it.setText(0, entry.name)
                it.setBackground(0, QBrush(DIFF_COLORS["staged"]))
                it.setData(0, _ROLE_PLACEHOLDER, False)   # 해치 대신 준비색
                it.setToolTip(0, f"병합 준비: {arrow}")
        else:
            self._decorate_file(ia, entry.name, entry, "a")
            self._decorate_file(ib, entry.name, entry, "b")

    def _update_merge_btn(self):
        # A 폴더로 병합 = b_to_a 준비분 / B 폴더로 병합 = a_to_b 준비분.
        want = {st.direction for st in self._staged_files.values()}
        self.merge_btn_a.setEnabled(DIR_B2A in want and not self._merging)
        self.merge_btn_b.setEnabled(DIR_A2B in want and not self._merging)

    def _merge_plan(self, direction: str):
        """이 방향 준비분의 (복사 목록 [(src, dst, rel)], 파일 쌍이 준비 당시와 달라진 rel 목록).
        목록이 아니라 **디스크**를 다시 본다 — 스캔한 뒤에 바뀌었을 수 있다."""
        pairs, changed = [], []
        for st in self._staged_files.values():
            if st.direction != direction:
                continue
            rel = st.rel_path.replace("/", os.sep)
            path_a = st.path_a or os.path.join(self._root_a, rel)
            path_b = st.path_b or os.path.join(self._root_b, rel)
            if (os.path.isfile(path_a) != bool(st.path_a)
                    or os.path.isfile(path_b) != bool(st.path_b)):
                changed.append(st.rel_path)
                continue
            src, dst = (path_a, path_b) if direction == DIR_A2B else (path_b, path_a)
            pairs.append((src, dst, st.rel_path))
        return pairs, changed

    def _merge_execute(self, side: str):
        """side='a'면 B→A(b_to_a) 준비분을, 'b'면 A→B(a_to_b) 준비분을 복사.
        실제 복사는 FolderMergeWorker(백그라운드)에서 — UI 프리즈 방지."""
        if self._refuse_while_merging():
            return
        target_dir = DIR_B2A if side == "a" else DIR_A2B
        pairs, changed = self._merge_plan(target_dir)
        if changed:
            self._refuse_changed_plan(changed)
            return
        if not pairs:
            return
        dest = "A" if side == "a" else "B"
        if QMessageBox.question(
                self, "병합 실행",
                f"파일 {len(pairs)}개를 {dest} 폴더로 복사합니다. 같은 이름의 파일은 덮어씁니다.\n"
                f"계속하시겠습니까?") != QMessageBox.Yes:
            return
        # 묻는 동안 스캔이 끝나거나 파일이 바뀌었으면 대답한 것과 다른 목록이다
        now, changed = self._merge_plan(target_dir)
        if changed or now != pairs:
            seen = {rel for _s, _d, rel in now}
            self._refuse_changed_plan(changed or [p[2] for p in pairs if p[2] not in seen])
            return

        self._merging = True
        self._update_merge_btn()
        self._say(f"{dest} 폴더로 복사하는 중...")
        self._progress(0, 0)

        w = FolderMergeWorker(pairs)
        w.setParent(self)
        w.progress.connect(self._progress)
        w.done.connect(lambda d, f, m, dest=dest, rels=[p[2] for p in pairs]:
                       self._on_merge_done(d, f, m, dest, rels))
        w.error.connect(self._on_merge_error)
        w.finished.connect(w.deleteLater)
        self._merge_worker = w
        w.start()

    def _refuse_changed_plan(self, rels):
        QMessageBox.warning(
            self, "병합 실행",
            f"병합 준비 후 파일 {len(rels)}개가 추가되거나 삭제되어 복사를 중단했습니다.\n"
            + "\n".join(rels[:10])
            + "\n\n목록을 새로 고칩니다. 병합 준비를 확인한 후 다시 실행하세요.")
        self.rescan_keep_staged()

    def _on_merge_done(self, done, fails, merged_rels, dest, rels):
        self._merging = False
        self._end_progress()
        for rel in rels:                         # 실행한 준비는 끝났다. 반대 방향 준비는 남는다
            self._staged_files.pop(rel.lower(), None)
        self._merged_files.update(merged_rels)   # 연파랑 '병합' 표시 유지
        root = self._root_a if dest == "A" else self._root_b
        written = [os.path.join(root, rel.replace("/", os.sep)) for rel in merged_rels]
        if written:
            # 그 파일을 열어 둔 파일 비교 탭은 옛 비교를 보여 주고, 그 좌표로 저장하면 다른 행을 덮었다
            # (검수 실측). 알려서 다시 비교하게(준비가 있으면 저장을 막게) 한다.
            self.files_written.emit(written)

        def _after():
            if not fails:
                self._say(f"병합 완료: 파일 {done}개를 {dest} 폴더로 복사했습니다." + self._scan_note)

        self._rescan(after=_after, keep_staged=True)   # 상태 갱신(복사된 파일은 동일로)
        if fails:
            # after 에 맡기지 않는다 — 스캔이 겹치면 낡은 after 는 버려져 실패를 알리지 못한다
            QMessageBox.warning(
                self, "병합 일부 실패",
                f"파일 {done}개를 복사했습니다.\n복사하지 못한 파일 {len(fails)}개:\n" + "\n".join(fails[:10]))

    def _on_merge_error(self, msg: str):
        self._merging = False
        self._end_progress()
        self._update_merge_btn()
        self._say(f"병합을 완료하지 못했습니다: {msg}")
        QMessageBox.critical(self, "병합 오류", f"파일을 복사하지 못했습니다.\n\n{msg}")

    # ── 파일 비교 탭의 저장 반영(gaps-04) ─────────────────────────────────────────

    def note_file_changed(self, path: str) -> bool:
        """파일 비교 탭이 path 를 저장했다 — 이 폴더 비교에 든 파일이면 목록을 다시 판정한다. 들었으면 True.

        예전엔 아무 신호도 없어, 저장해서 두 파일이 같아져도 목록은 '변경'(노랑)으로 남았고 새로고침을
        눌러야 했다. 다시 판정은 스캔 캐시(경로·mtime·크기) 덕에 바뀐 파일만 다시 비교한다.
        보이지 않는 탭이면 다시 볼 때 한다(on_tab_shown)."""
        p = os.path.normcase(os.path.abspath(path))
        inside = False
        for root in (self._root_a, self._root_b):
            if not root:
                continue
            r = os.path.normcase(os.path.abspath(root))
            try:
                inside = inside or os.path.commonpath([r, p]) == r
            except ValueError:            # 드라이브가 다르다
                pass
        if not inside:
            return False
        if self.isVisible():
            self.rescan_keep_staged()
        else:
            self._rescan_when_shown = True
        return True

    def on_tab_shown(self):
        if getattr(self, "_rescan_when_shown", False):
            self._rescan_when_shown = False
            self.rescan_keep_staged()

    def rescan_keep_staged(self):
        """다시 스캔하되 파일 병합 준비(주황)와 병합 표시(연파랑)는 그대로 둔다. 겹쳐 불러도 준비는 그대로다.
        폴더 병합이 도는 중이면 하지 않는다 — 끝나면 어차피 다시 스캔한다."""
        if not self._merging:
            self._rescan(keep_staged=True)

    # ── MainWindow 공개 API ─────────────────────────────────────────────────────

    def shutdown(self):
        """탭/앱 종료 시 실행 중 워커를 안전하게 정리(QThread 파괴 크래시 방지).
        스캔은 겹친 것까지 그만두게 하고 기다린다. 병합은 파일을 쓰는 중이므로 중단하지 않고 완주시킨다
        (저장 워커와 동일 원칙)."""
        self._stop_scans()
        for w in self.findChildren(QThread):
            w.blockSignals(True)
            w.wait()

    def folder_a(self) -> str:
        return self._root_a

    def folder_b(self) -> str:
        return self._root_b

    def set_folders(self, path_a: str = "", path_b: str = ""):
        if self._refuse_while_merging():
            return
        if path_a:
            self._set_side("a", path_a)
        if path_b:
            self._set_side("b", path_b)
        self._rescan()

    def tab_paths(self) -> list:
        """탭 툴팁에 적을 [(이름, 경로)]."""
        return [("A", self._root_a), ("B", self._root_b)]

    def tab_title(self) -> str:
        a = os.path.basename(self._root_a.rstrip("/\\")) if self._root_a else ""
        b = os.path.basename(self._root_b.rstrip("/\\")) if self._root_b else ""
        if a and b:
            return f"📁 {a} ↔ {b}"
        if a:
            return f"📁 {a}"
        if b:
            return f"📁 {b}"
        return "📁 폴더 비교"
