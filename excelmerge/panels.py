"""A/B 파일 패널 (excel_diff_merge.py에서 분리)."""
import os

from PyQt5.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout, QPushButton, QLabel,
    QFileDialog, QMessageBox, QShortcut, QSizePolicy, QStyle, QSplitter,
)
from PyQt5.QtCore import Qt, pyqtSignal, QSize
from PyQt5.QtGui import QKeySequence

from . import file_errors
from .merge_notes import READ_ONLY_HINT, is_read_only
from .theme import CELL_DIFF_HL, DROP_HIGHLIGHT_QSS, ui_font
from .widgets import (
    AX_COL, AX_ROW, CellEditWidget, DropLineEdit, ExcelTableView, PathHistoryDropdown,
    _extract_supported_path, _extract_folder_path,
)


def _tsv_cell(text: str) -> str:
    """엑셀이 읽는 TSV 한 칸 — 탭·줄바꿈·따옴표가 들어 있으면 큰따옴표로 감싼다.

    감싸지 않으면 값 안의 탭이 칸을, 줄바꿈이 행을 갈라 붙여넣기가 통째로 어긋난다
    (이 도구가 다루는 텍스트 테이블에는 줄바꿈이 든 셀이 흔하다).
    """
    if any(ch in text for ch in ("\t", "\r", "\n", '"')):
        return '"' + text.replace('"', '""') + '"'
    return text


class FilePanel(QWidget):
    file_loaded = pyqtSignal(str)
    status_message = pyqtSignal(str)   # 복사 결과 등 → 상위(DiffView) 상태바
    path_restored = pyqtSignal()      # 경로를 앞서 받아들인 파일로 되돌렸다
    folder_loaded = pyqtSignal(str)   # 폴더가 드롭/선택됨 → 상위(탭)가 폴더 모드로 전환

    def __init__(self, label: str, side: str, parent=None, model=None,
                 history_side: str | None = None, drop_hint: bool = True):
        """model: 표에 넣을 모델(3파일 화면). history_side: 경로 히스토리 쪽(기본 = side).
        drop_hint: 제목 옆 '끌어다 놓으세요' 안내 — 패널이 셋이면 폭을 넓혀 빼는 편이 낫다."""
        super().__init__(parent)
        self.side = side
        self.setAcceptDrops(True)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(4, 4, 4, 4)
        layout.setSpacing(4)

        header = QHBoxLayout()
        title = QLabel(label)
        title.setFont(ui_font(10, bold=True))
        self.title_label = title
        header.addWidget(title)
        # 쓰기 속성이 꺼진 파일(체크아웃 전) 표시 — 저장을 눌러 봐야 알던 것을 미리 보인다.
        self.read_only_label = QLabel("읽기 전용", self)
        self.read_only_label.setObjectName("read_only_label")
        self.read_only_label.setFont(ui_font(9, bold=True))
        self.read_only_label.setStyleSheet(
            "color: #8a4b00; background: #fff1d6; border: 1px solid #e0b060;"
            " border-radius: 3px; padding: 0px 5px;")
        self.read_only_label.setToolTip(READ_ONLY_HINT)
        # 테두리만큼 줄이 높아지면 한쪽만 읽기 전용일 때 좌우 표의 행이 1px 어긋난다 — 제목 높이에 맞춘다
        self.read_only_label.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Ignored)
        self.read_only_label.setVisible(False)
        header.addWidget(self.read_only_label)
        self._want_drop_hint = drop_hint
        # 부모를 먼저 준다 — 부모 없이 setVisible(True) 하면 탭을 열 때마다 이 글이 별도 창으로 잠깐 떴다
        self._drop_hint = QLabel("  Excel, CSV, JSON, uasset 파일 또는 폴더를 끌어다 놓으세요", self)
        self._drop_hint.setStyleSheet("color: #888; font-size: 9pt;")
        self._drop_hint.setFont(ui_font(9))
        header.addWidget(self._drop_hint)
        self._drop_hint.setVisible(drop_hint)
        header.addStretch()
        layout.addLayout(header)

        file_row = QHBoxLayout()
        self.path_edit = DropLineEdit()
        # 이 탭에 새 파일·폴더를 넣기 전에 묻는 함수(뷰가 단다) — False 면 넣지 않고 경로칸을 되돌린다.
        # 저장하지 않은 병합 준비가 경로칸 Enter·끌어 놓기 한 번에 조용히 사라졌다(검수 tabs_loading-01).
        self.load_guard = None
        self._path = ""              # 받아들인 경로(get_path)
        self._accepted_path = ""     # 그 가운데 마지막으로 있던 파일 — 거절하면 경로칸을 이것으로 되돌린다
        self.path_edit.setPlaceholderText("파일 또는 폴더 경로를 입력하거나 끌어다 놓으세요")
        # 편집 가능 — 파일/폴더 경로를 직접 입력·붙여넣기(Enter로 로드). 표준 편집
        # 컨텍스트 메뉴(붙여넣기)를 쓰도록 CustomContextMenu는 지정하지 않는다.
        self.path_edit.file_dropped.connect(self._on_file_dropped)
        self.path_edit.returnPressed.connect(self._on_path_entered)
        # ▼ 최근에 연 경로 — 고르면 Enter 를 친 것과 같은 길로 불러온다(파일/폴더 모두)
        self.history = PathHistoryDropdown(self.path_edit, history_side or side,
                                           self._on_history_pick)
        browse_btn = QPushButton()
        browse_btn.setIcon(self.style().standardIcon(QStyle.SP_DirOpenIcon))
        browse_btn.setFixedSize(32, 32)
        browse_btn.setIconSize(QSize(18, 18))
        browse_btn.setToolTip("찾아보기")
        browse_btn.setFocusPolicy(Qt.NoFocus)   # 눌러도 키보드 포커스는 표에 남긴다
        browse_btn.clicked.connect(self._browse)

        self.save_btn = QPushButton()
        self.save_btn.setIcon(self.style().standardIcon(QStyle.SP_DialogSaveButton))
        self.save_btn.setFixedSize(32, 32)
        self.save_btn.setIconSize(QSize(18, 18))
        self.save_btn.setToolTip("파일 저장")
        self.save_btn.setEnabled(False)
        self.save_btn.setObjectName("save_btn")
        self.save_btn.setFocusPolicy(Qt.NoFocus)

        file_row.addWidget(self.path_edit)
        file_row.addWidget(browse_btn)
        file_row.addWidget(self.save_btn)
        layout.addLayout(file_row)

        # 셀 값 표시란 — 선택 셀의 값 확인용 (읽기전용, 직접 수정 불가)
        self.cell_edit = CellEditWidget()
        self.cell_edit.setPlaceholderText("셀을 선택하면 값이 여기에 표시됩니다")
        self.cell_edit.setFont(ui_font(9))
        self.cell_edit.setEnabled(False)
        self._selected_cell: tuple | None = None   # (row, col) 현재 선택 셀
        self._row_meta: list = []   # [(orig_a_row, orig_b_row), ...]
        self._staged_display: dict[tuple, str] = {}   # (r,c) → 병합 준비 셀의 셀값란 표시 문자열

        self.table = ExcelTableView(side, model=model)
        # QTableView에는 itemSelectionChanged가 없다 — selectionModel은 ctor에서
        # 1회 생성 후 교체되지 않으므로 여기서 connect해도 안전하다.
        self.table.selectionModel().selectionChanged.connect(
            lambda *_: self._on_table_selection_changed())

        # 셀값란/테이블을 수직 스플리터로 — 핸들을 드래그해 셀값란 높이를 조절.
        self.v_split = QSplitter(Qt.Vertical)
        self.v_split.setChildrenCollapsible(False)
        self.v_split.addWidget(self.cell_edit)
        self.v_split.addWidget(self.table)
        self.v_split.setStretchFactor(0, 0)
        self.v_split.setStretchFactor(1, 1)
        self.v_split.setSizes([self.cell_edit.sizeHint().height(), 100000])
        layout.addWidget(self.v_split)

        # 컨텍스트를 반드시 위젯 범위로 — 기본값(WindowShortcut)이면 A/B 두 패널이
        # 같은 창에 똑같은 Ctrl+C 를 등록한 꼴이라 Qt 가 '모호함'으로 보고
        # activated 를 아예 쏘지 않는다(= 복사가 통째로 죽는다. 실측으로 확인).
        copy_sc = QShortcut(QKeySequence("Ctrl+C"), self)
        copy_sc.setContext(Qt.WidgetWithChildrenShortcut)
        copy_sc.activated.connect(self._on_copy_shortcut)

    def refresh_read_only(self) -> bool:
        """지금 경로의 파일이 읽기 전용인지 다시 보고 제목 옆에 표시한다. 저장할 수 있는 형식만 —
        비교 전용 형식(CSV·JSON·uasset)은 어차피 쓰지 않는다. 안내 글은 자리를 비켜 준다(창 최소 폭 유지)."""
        path = self.get_path()
        ro = (os.path.splitext(path)[1].lower() in (".xlsx", ".xlsm", ".xls")
              and is_read_only(path))
        self.read_only_label.setVisible(ro)
        self._drop_hint.setVisible(self._want_drop_hint and not ro)
        return ro

    def _on_table_selection_changed(self):
        if self.table._populating:
            return
        self._refresh_cell_edit_from_selection()

    def _refresh_cell_edit_from_selection(self):
        """현재 선택 셀에 맞게 cell_edit 값/활성 상태를 갱신."""
        model = self.table.model()
        cell = self.table._single_selected_cell()   # 대량 선택에서도 O(range 수)
        if cell is not None:
            r, c = cell
            self._selected_cell = (r, c)
            display = model.display_text(r, c)
            if model.cell_kind(r, c) in ("staged", "merged"):
                override = self._staged_display.get((r, c))
                self.cell_edit.setText(override if override is not None else display)
            else:
                # 값 표시 + A/B 차이 문자 강조 (modified 셀에서만 range 존재)
                ranges = model.diff_char_ranges(r, c)
                if ranges:
                    self.cell_edit.set_highlighted(display, ranges, CELL_DIFF_HL)
                else:
                    self.cell_edit.setText(display)
            self.cell_edit.setEnabled(True)
        else:
            self._selected_cell = None
            self.cell_edit.clear()
            self.cell_edit.setEnabled(False)

    def _sync_cell_edit(self):
        """mirror_selection 후 cell_edit 값을 현재 선택 셀에 맞게 갱신 (포커스 이동 없음)."""
        self._refresh_cell_edit_from_selection()

    @staticmethod
    def _accepts(mime) -> bool:
        return bool(_extract_supported_path(mime) or _extract_folder_path(mime))

    def dragEnterEvent(self, event):
        if self._accepts(event.mimeData()):
            event.acceptProposedAction()
            self._set_drop_highlight(True)
        else:
            event.ignore()

    def dragMoveEvent(self, event):
        if self._accepts(event.mimeData()):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragLeaveEvent(self, _event):
        self._set_drop_highlight(False)

    def dropEvent(self, event):
        self._set_drop_highlight(False)
        mime = event.mimeData()
        fpath = _extract_supported_path(mime)     # 파일 우선
        if fpath:
            self._on_file_dropped(fpath)
            event.acceptProposedAction()
            return
        dpath = _extract_folder_path(mime)
        if dpath:
            # 폴더 → 상위 탭이 폴더 비교로 전환하도록 신호만 방출
            self._emit_folder(dpath)
            event.acceptProposedAction()

    def _set_drop_highlight(self, active: bool):
        if active:
            self.setStyleSheet(DROP_HIGHLIGHT_QSS)
        else:
            self.setStyleSheet("")

    def _guard_ok(self, kind: str = "file") -> bool:
        """새 파일·폴더(kind)를 받아도 되나(load_guard). 거절하면 경로칸을 받아들였던 경로로 되돌린다."""
        if self.load_guard is not None and not self.load_guard(kind):
            self._restore_path()
            return False
        return True

    def _emit_folder(self, path: str):
        if self._guard_ok("folder"):
            self.folder_loaded.emit(path)

    def _on_file_dropped(self, path: str):
        if not self._guard_ok():
            return
        self.set_path(path)
        self.file_loaded.emit(path)

    def _copy_path(self):
        path = self.path_edit.text().strip()
        if path:
            QApplication.clipboard().setText(path)

    def _on_copy_shortcut(self):
        """Ctrl+C — 표에 포커스면 선택 영역을 TSV로, 그 밖에선 경로를 복사.

        틀 고정 오버레이(_FrozenView)는 본체 표의 자식이라 부모를 타고 올라가면
        여기서 '표 포커스'로 잡힌다 — 밴드 안에서 눌러도 같은 선택이 복사된다.

        경로칸·셀값란에서 **글자를 골라 둔 상태**면 여기까지 오지 않는다: 그 위젯들이
        ShortcutOverride 로 앱 단축키를 끄고 **자기 기본 복사**(고른 글자만)를 한다 —
        그게 윈도우 표준 동작이다. 경로칸은 편집 가능이라 Qt 가 알아서 해 주지만,
        셀값란은 읽기전용이라 Qt 가 안 해 준다(CellEditWidget.event 가 직접 한다).
        고른 게 없으면 그대로 내려와 경로를 복사한다.
        """
        focused = QApplication.focusWidget()
        w = focused
        while w is not None:
            if w is self.table:
                self._copy_selection_as_tsv()
                return
            if w is self:
                break
            w = w.parentWidget()
        self._copy_path()

    def _copy_selection_as_tsv(self):
        """선택 영역을 엑셀이 그대로 붙여넣을 수 있는 TSV 로 클립보드에 복사한다.

        - **화면에서 볼 수 없는 행/열은 뺀다.** '변경점만 보기'로 숨은 행이 그렇다
          (Ctrl+A 는 숨은 행까지 잡는다 — 엑셀도 필터가 걸리면 보이는 행만 복사한다).
          틀 고정 밴드는 본체에서 숨김이지만 오버레이에 보이므로 포함한다(_navigable).
        - 선택이 닿은 행·열만 추려 붙인다. 사각형 선택이면 그대로고, 떨어진 두 열을
          고른 경우엔 그 둘이 나란히 나온다(엑셀은 이 경우 복사를 거부한다).
        - 사각형 안에서 고르지 않은 칸은 빈칸으로 둔다.
        """
        tbl = self.table
        model = tbl.model()
        sm = tbl.selectionModel()
        indexes = sm.selectedIndexes() if sm is not None else []
        if not indexes:
            self.status_message.emit("복사할 셀을 선택하세요.")
            return
        picked = {(idx.row(), idx.column()) for idx in indexes}
        rows = sorted({r for r, _c in picked if tbl._navigable(AX_ROW, r)})
        cols = sorted({c for _r, c in picked if tbl._navigable(AX_COL, c)})
        if not rows or not cols:
            self.status_message.emit("선택한 셀이 표시되지 않아 복사할 수 없습니다.")
            return
        lines = ["\t".join(_tsv_cell(model.display_text(r, c)) if (r, c) in picked else ""
                           for c in cols)
                 for r in rows]
        QApplication.clipboard().setText("\r\n".join(lines))
        self.status_message.emit(f"복사 완료: {len(rows)}행 × {len(cols)}열")

    # 폴더 선택용 센티넬 파일명 — 네이티브 파일 대화상자에서 이 이름으로 '열기'하면
    # 해당 폴더를 폴더 비교로 처리한다(Windows엔 파일+폴더 동시 선택 대화상자가 없어 우회).
    _FOLDER_SENTINEL = "폴더 선택."

    def _on_history_pick(self, path: str):
        self.path_edit.setText(path)
        self._on_path_entered()

    def _on_path_entered(self):
        """경로칸에 직접 입력한 경로를 파일/폴더로 판별해 로드 (Enter)."""
        p = self.path_edit.text().strip().strip('"')
        if not p:
            return
        if os.path.isdir(p):
            self._emit_folder(p)
        elif os.path.isfile(p):
            self._on_file_dropped(p)
        else:
            QMessageBox.warning(self, "알림", file_errors.path_failure(p))
            if self._accepted_path:              # 그대로 두면 새로고침이 이 경로를 읽어 지금 비교가 사라진다
                self._restore_path()

    def _restore_path(self):
        self.set_path(self._accepted_path)
        self.path_restored.emit()

    def _browse(self):
        """찾아보기 — 네이티브 윈도우 파일 대화상자.
        파일을 고르면 셀 비교. 폴더는 그 폴더로 들어가 파일명 '폴더 선택.' 그대로
        '열기'하면 그 폴더가 폴더 비교로 처리된다(파일 존재 검사 없는 AnyFile 모드)."""
        current = self.path_edit.text().strip()
        init_dir = (os.path.dirname(current) if current and os.path.exists(current)
                    else os.path.expanduser("~"))
        dlg = QFileDialog(self, "비교할 파일 또는 폴더 선택")
        dlg.setAcceptMode(QFileDialog.AcceptOpen)
        dlg.setFileMode(QFileDialog.AnyFile)   # 비존재 이름 허용(센티넬 반환용)
        dlg.setNameFilter(
            "Excel/CSV/JSON/uasset "
            "(*.xlsx *.xls *.xlsm *.csv *.tsv *.json *.uasset);;모든 파일 (*)")
        dlg.setDirectory(init_dir)
        dlg.selectFile(self._FOLDER_SENTINEL)   # 파일명 칸 기본값 = 폴더 선택 센티넬
        if not dlg.exec_():
            return
        sel = dlg.selectedFiles()
        path = sel[0] if sel else ""
        if not path:
            return
        # 센티넬 문자열 매칭에 의존하지 않는다 — Windows가 파일명 끝 마침표를 제거해
        # '폴더 선택.' → '폴더 선택'이 되므로. 경로 존재 여부로 견고하게 판정:
        if os.path.isfile(path):          # 실제 파일 → 셀 비교
            self._on_file_dropped(path)
        elif os.path.isdir(path):         # 실제 폴더 반환 → 폴더 비교
            self._emit_folder(path)
        else:                             # 비존재 이름(센티넬 등) → 그 상위 폴더 선택으로 간주
            folder = os.path.dirname(path)
            if os.path.isdir(folder):
                self._emit_folder(folder)

    def get_path(self) -> str:
        """받아들인 파일. 경로칸의 글자가 아니다 — 새 경로를 적고 Enter 를 누르기 전이거나 질문 창이 떠 있는 동안 읽기 ·
        저장이 끝나면, 글자로 견주던 때는 다른 파일의 결과로 보고 버렸다(표가 비고 병합 준비가 풀렸다)."""
        return self._path.strip()

    def typed_path(self) -> str:
        """경로칸에 적힌 경로 — 아직 받아들이지 않았을 수 있다. 탐색기의 '경로로 복사' 가 붙이는 따옴표는 뺀다."""
        return self.path_edit.text().strip().strip('"').strip()

    def accept_typed(self):
        """적힌 경로를 받아들인다 — 새로고침하거나 다른 칸에 파일을 넣으면 Enter 를 누르지 않은 경로도 연다.
        없는 파일이어도 받아들여 이유를 알리지만, 되돌릴 경로로 삼지는 않는다."""
        path = self.typed_path()
        if path != self.path_edit.text().strip():
            self.path_edit.setText(path)
        self._path = path
        if not path or os.path.isfile(path):
            self._accepted_path = path

    def set_path(self, path: str):
        self._path = self._accepted_path = path
        self.path_edit.setText(path)

    def populate(self, diff_matrix: list[list], merged_set: set = None,
                 staged: dict = None, row_meta: list = None,
                 excluded_cols: set = None, col_meta: list = None):
        self.table.populate(diff_matrix, self.side, merged_set, staged, row_meta,
                            excluded_cols, col_meta)
        self._refresh_cell_edit_from_selection()     # 새 표에는 고른 셀이 없다 — 앞 표의 값을 남기지 않는다

    def preview(self, data: list[list]):
        self.table.populate_preview(data)
        self._refresh_cell_edit_from_selection()

