"""메인 윈도우 — 탭 컨테이너 셸.

여러 개의 "파일 비교"(DiffView)와 "폴더 비교"(FolderCompareView) 탭을 담는다.
실제 비교/병합 UI·로직은 각 탭 위젯에 있고, MainWindow는 다음만 담당한다:
 - 상단 탭 스트립(QTabWidget, 닫기 버튼) + 우상단 "＋파일 / ＋폴더" 코너 버튼
 - 하단 상태바 — 탭마다 자기 문구와 진행률(TabStatus)을 두고 앞에 있는 탭의 것을 그린다
 - 탭 열기(중복 방지)/닫기, 창 제목 갱신
 - 커맨드라인(-s/-d) 진입 — 파일이면 파일 비교 탭, 폴더면 폴더 비교 탭
 - 3파일 비교(Diff3View) 탭 — '＋ 3파일 비교' 버튼, 커맨드라인 -b(기준)·-r(결과)
"""
import os

from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QHBoxLayout, QMessageBox, QPushButton, QTabWidget,
    QTabBar, QToolButton, QShortcut,
)
from PyQt5.QtGui import QKeySequence, QIcon
from PyQt5.QtCore import Qt, QSize

# 탭 닫기 버튼 — 윈도우 표준 느낌의 은은한 회색 ✕ (hover 시 연회색 배경).
_TAB_CLOSE_QSS = (
    "QToolButton { border: none; background: transparent; color: #909090;"
    " font-size: 12px; padding: 0; }"
    "QToolButton:hover { background: #d0d0d0; border-radius: 3px; color: #333; }"
    "QToolButton:pressed { background: #b8b8b8; }"
)

from . import __version__
from . import confirm
from .diff_view import DiffView
from .logutil import log
from .statusbar import StatusBar, TabStatus
from .theme import APP_QSS, load_app_icon, ui_font


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        # 타이틀바는 툴명 + 버전으로 고정 (탭의 파일/폴더명은 노출하지 않음).
        self.setWindowTitle(f"ExcelMerge v{__version__}")
        # 작업 표시줄·Alt+Tab에서도 타이틀바와 동일한 앱 아이콘이 보이도록 명시 지정.
        self.setWindowIcon(load_app_icon())
        self.resize(1400, 800)
        self.setStyleSheet(APP_QSS)

        # ── 상태바 — 앞에 있는 탭의 문구와 막대를 그린다(우측 진행률 바 내장) ──
        self.status = StatusBar()
        self.setStatusBar(self.status)

        # ── 탭 컨테이너 ──
        self.tabs = QTabWidget()
        self.tabs.setObjectName("main_tabs")
        # 기본 닫기 버튼 대신 커스텀(표준 느낌) ✕ 버튼을 탭마다 직접 단다.
        self.tabs.setTabsClosable(False)
        self.tabs.setMovable(True)
        self.tabs.setDocumentMode(True)
        self.setCentralWidget(self.tabs)
        # 탭을 앞에 놓을 때 — 상태바를 그 탭의 것으로 바꾸고, 그 탭이 미뤄 둔 다시 비교·안내를 한다
        self.tabs.currentChanged.connect(self._on_tab_changed)
        # 다른 프로그램(P4V)에서 체크아웃하고 돌아오면 '읽기 전용' 표시를 맞춘다
        QApplication.instance().applicationStateChanged.connect(self._on_app_state)

        # ── 우상단 코너: 새 비교 탭 열기 버튼 (파일/폴더 통합) ──
        corner = QWidget()
        corner_lay = QHBoxLayout(corner)
        corner_lay.setContentsMargins(4, 2, 4, 2)
        corner_lay.setSpacing(4)
        # 업데이트는 **이 버튼을 눌렀을 때만** 확인·설치한다. 예전에는 시작할 때 자동으로
        # 확인해 확인 창 없이 교체했는데, 그 강제 업데이트가 불편하다는 피드백을 받았다.
        self._update_manifest = None     # 마지막 조회에서 알아낸 새 버전 정보
        self._update_available = None    # True=받을 게 있음 / False=최신 / None=모름
        self._close_confirmed = False    # 닫아도 되는지 이미 물었다(업데이트 설치)
        self.update_btn = QPushButton("업데이트 확인")
        self.update_btn.setObjectName("update_btn")
        self.update_btn.setFont(ui_font(9))
        self.update_btn.setFocusPolicy(Qt.NoFocus)   # 눌러도 키보드 포커스는 표에 남긴다
        self.update_btn.clicked.connect(self._check_updates)
        corner_lay.addWidget(self.update_btn)
        self._set_update_state(None)                 # 모를 땐 흐리게 시작

        new_btn = QPushButton("＋ 새 비교")
        new_btn.setFont(ui_font(9))
        new_btn.setToolTip("새 탭에서 파일 또는 폴더를 비교합니다")
        new_btn.setFocusPolicy(Qt.NoFocus)
        new_btn.clicked.connect(self._new_tab)
        corner_lay.addWidget(new_btn)

        merge3_btn = QPushButton("＋ 3파일 비교")
        merge3_btn.setFont(ui_font(9))
        merge3_btn.setToolTip("기준 파일과 두 변경본을 "
                              "비교하고 병합합니다")
        merge3_btn.setFocusPolicy(Qt.NoFocus)
        merge3_btn.clicked.connect(lambda: self.open_merge3())
        corner_lay.addWidget(merge3_btn)
        self.tabs.setCornerWidget(corner, Qt.TopRightCorner)
        # QTabWidget 은 코너 칸 높이를 **탭 높이로 자른다**(탭 바 setMinimumHeight 는 무시됨).
        # 탭 높이는 ✕ 버튼이 받쳐 주고 있었는데, 탭이 하나일 때 ✕ 를 숨기자(v231) 탭이 글자
        # 높이로 줄어 코너 버튼이 19px 로 눌려 글자가 잘렸다(필요 27px, Windows 실측).
        # 그래서 탭 최소 높이를 코너가 필요한 높이 + 1px(문서 모드 밑선, 실측)로 준다.
        # 스타일시트로 준다 — QTabBar 하위 클래스로 tabSizeHint 를 덮어쓰면 전체 테스트에서
        # 다른 테스트의 Qt 슬롯이 엉뚱한 인자로 불리는 예외가 간헐적으로 났다(5회 중 4회, v231 은 2회 중 0회).
        # '>' 로 이 탭 바에만 건다 — 탭 안의 시트 탭(sheet_tabs)엔 번지지 않게.
        self.setStyleSheet(
            APP_QSS + "\nQTabWidget#main_tabs > QTabBar::tab "
            f"{{ min-height: {corner.sizeHint().height() + 1}px; }}\n")

        # ── 탭 이동/닫기 단축키 (탭이 많을 때 빠른 순회) ──
        # Ctrl+Tab: 다음 탭 / Ctrl+Shift+Tab: 이전 탭 / Ctrl+W: 현재 탭 닫기.
        self._install_tab_shortcuts()

        # 시작 시 빈 비교 탭 하나 — 파일/폴더 아무거나 드롭하면 그에 맞게 동작
        self._new_tab()

    # ── 탭 단축키 ──────────────────────────────────────────────────────────────

    def _install_tab_shortcuts(self):
        specs = [
            (QKeySequence("Ctrl+Tab"), lambda: self._cycle_tab(1)),
            (QKeySequence("Ctrl+Shift+Tab"), lambda: self._cycle_tab(-1)),
            # 일부 환경에서 Ctrl+Tab이 위젯에 먼저 먹히는 경우를 위한 표준 대체 바인딩.
            (QKeySequence(Qt.CTRL | Qt.Key_PageDown), lambda: self._cycle_tab(1)),
            (QKeySequence(Qt.CTRL | Qt.Key_PageUp), lambda: self._cycle_tab(-1)),
            (QKeySequence("Ctrl+W"), self._close_current_tab),
        ]
        for seq, slot in specs:
            sc = QShortcut(seq, self)
            sc.setContext(Qt.ApplicationShortcut)
            sc.activated.connect(slot)

    def _cycle_tab(self, step: int):
        """활성 탭을 step(±1)만큼 이동 — 양끝에서 순환(wrap)."""
        n = self.tabs.count()
        if n <= 1:
            return
        self.tabs.setCurrentIndex((self.tabs.currentIndex() + step) % n)

    def _close_current_tab(self):
        idx = self.tabs.currentIndex()
        if idx >= 0:
            self._close_tab(idx)

    # ── 탭 열기 ────────────────────────────────────────────────────────────────

    def _add_tab(self, widget: QWidget, title: str) -> QWidget:
        idx = self.tabs.addTab(widget, title)
        self._install_close_button(widget)
        self._apply_tab_icon(widget)
        self.tabs.setCurrentIndex(idx)
        return widget

    def _apply_tab_icon(self, view: QWidget):
        """탭 라벨 좌측의 파일 형식 아이콘 갱신.
        DiffView는 tab_icon()(파일형식 PNG)을 제공하고, 폴더 비교 등은 없으므로
        null 아이콘으로 두어 자체 이모지 라벨(📁)을 유지한다."""
        idx = self.tabs.indexOf(view)
        if idx < 0:
            return
        icon = view.tab_icon() if hasattr(view, "tab_icon") else QIcon()
        self.tabs.setTabIcon(idx, icon)

    def _install_close_button(self, view: QWidget):
        """탭에 표준 느낌의 커스텀 닫기 버튼(✕)을 단다 — 탭이 하나뿐이면 달지 않는다."""
        self._sync_close_buttons()

    def _sync_close_buttons(self):
        """탭이 하나뿐이면 ✕ 를 떼고, 둘 이상이면 없는 탭에 단다 — 마지막 탭을 닫으면 빈 탭을
        새로 만드는 동작이라 닫을 이유가 없고, 누르면 엉뚱한 창이 잠깐 떴다(사용자 제보)."""
        bar = self.tabs.tabBar()
        n = self.tabs.count()
        for i in range(n):
            if bar.tabButton(i, QTabBar.RightSide) is None:
                self._make_close_button(self.tabs.widget(i))
            btn = bar.tabButton(i, QTabBar.RightSide)
            if btn is not None and btn.isHidden() == (n > 1):
                # 숨김은 지웠다 다시 달지 않고 크기만 0 으로 — 떼고 다는 것을 되풀이하면 다른 화면에서
                # Qt 예외가 샜다(전체 테스트 실측). 크기를 줄여야 탭 폭에 빈자리가 남지 않는다.
                btn.setFixedSize(QSize(18, 18) if n > 1 else QSize(0, 0))
                btn.setVisible(n > 1)
                bar.setTabText(i, bar.tabText(i))      # 탭 폭 다시 계산

    def _make_close_button(self, view: QWidget):
        idx = self.tabs.indexOf(view)
        if idx < 0:
            return
        btn = QToolButton()
        btn.setText("✕")
        btn.setToolTip("탭 닫기")
        btn.setCursor(Qt.ArrowCursor)
        btn.setFocusPolicy(Qt.NoFocus)
        btn.setFixedSize(QSize(18, 18))
        btn.setStyleSheet(_TAB_CLOSE_QSS)
        btn.clicked.connect(lambda _=False, v=view: self._close_view(v))
        self.tabs.tabBar().setTabButton(idx, QTabBar.RightSide, btn)

    def _close_view(self, view: QWidget):
        idx = self.tabs.indexOf(view)
        if idx >= 0:
            self._close_tab(idx)

    def _set_update_state(self, available):
        """'업데이트 확인' 버튼의 강조/흐림 — True=받을 게 있음, False=최신, None=모름.

        **글자는 늘 '업데이트 확인'으로 고정한다** — 상태에 따라 라벨이 바뀌면 버튼 폭이
        들썩여 옆의 '＋ 새 비교'까지 밀린다. 대신 색으로 강조/흐림을 주고, 색을 구분하기
        어려운 경우를 위해 툴팁에 상태(새 버전 번호 / 최신)를 적는다.

        상태는 동적 속성으로 두고 QSS 가 그리게 한다(스타일 규칙을 theme.py 한곳에 모아
        두기 위해) — Qt 는 속성이 바뀌어도 스스로 다시 칠하지 않으므로 unpolish/polish
        로 강제한다.
        """
        self._update_available = available
        self.update_btn.setText("업데이트 확인")
        if available:
            ver = (self._update_manifest or {}).get("version", "")
            self.update_btn.setToolTip(
                (f"새 버전 v{ver}을(를) 사용할 수 있습니다 (현재 v{__version__})."
                 if ver else f"새 버전을 사용할 수 있습니다 (현재 v{__version__}).") + "\n"
                "클릭하여 업데이트를 설치하세요.")
        else:
            self.update_btn.setToolTip(
                f"이미 최신 버전입니다 (v{__version__})." if available is False else
                f"업데이트를 확인합니다 (현재 v{__version__}).\n"
                "업데이트를 설치하면 프로그램이 다시 시작됩니다.")
        self.update_btn.setProperty("hasUpdate", "true" if available else "false")
        self.update_btn.style().unpolish(self.update_btn)
        self.update_btn.style().polish(self.update_btn)

    def _on_update_state(self, available, manifest=None):
        # 버튼을 누른 조회는 manifest 를 넘기지 않는다 — 이미 알아 둔 버전 번호가 있으면
        # 그대로 살려서 'v199 받기' 라벨을 유지한다.
        if manifest is not None or not available:
            self._update_manifest = manifest
        self._set_update_state(available)

    def _probe_updates(self):
        """시작 직후 조용한 조회 — 버튼 표시만 정한다.

        창도 띄우지 않고 설치도 하지 않는다. 받을지 말지는 여전히 사용자가 버튼을
        눌러 정한다(v198 에서 없앤 강제 업데이트를 되살리지 않는다).
        """
        try:
            from .updater import probe_latest
            probe_latest(self, lambda m: self._on_update_state(bool(m), m))
        except Exception:
            log.debug("업데이트 표시 조회 실패", exc_info=True)

    def _check_updates(self):
        """'업데이트 확인' — 눌렀을 때만 조회한다.

        silent=False 라 결과를 항상 알려 준다(최신이면 '이미 최신 버전입니다', 조회
        실패면 경고). 새 버전이 있으면 받을지 물어본 뒤 설치·재시작한다.
        조회 결과로 버튼 강조도 갱신한다 — 눌러서 '최신'을 확인하면 흐려진다.
        """
        self.status.showMessage("업데이트 확인 중...")
        try:
            from .updater import check_for_updates
            check_for_updates(self, silent=False,
                              on_state=lambda av: self._on_update_state(av, None))
        except Exception:
            log.debug("업데이트 확인 실패", exc_info=True)
            QMessageBox.warning(self, "업데이트", "업데이트를 확인하지 못했습니다.")

    def _new_tab(self) -> DiffView:
        """빈 비교 탭을 열고 활성화한다(그리드 UI로 시작; 폴더 드롭 시 목록으로 전환)."""
        return self.open_file_compare()

    def _wire_diff_view(self, view: "DiffView"):
        """DiffView 탭 공통 배선 — 제목 갱신 + 폴더 드롭 시 폴더 모드 전환."""
        view.panel_a.file_loaded.connect(lambda _p, v=view: self._update_tab_title(v))
        view.panel_b.file_loaded.connect(lambda _p, v=view: self._update_tab_title(v))
        view.folder_requested.connect(
            lambda side, p, v=view: self._convert_to_folder(v, side, p))
        view.title_changed.connect(lambda v=view: self._update_tab_title(v))
        view.file_saved.connect(lambda path, v=view: self._on_file_saved(path, v))

    def open_file_compare(self, path_a: str = "", path_b: str = "",
                          record: bool = True) -> DiffView:
        """파일 비교 탭을 연다. 동일 (A, B) 경로 탭이 이미 있으면 그 탭으로 전환한다.
        record=False: 경로칸 히스토리에 남기지 않는다(폴더 비교 안에서 연 파일)."""
        existing = self._find_file_tab(path_a, path_b)
        if existing is not None:
            self.tabs.setCurrentWidget(existing)
            return existing

        # 경로가 주어졌고 현재 활성 탭이 '빈' 파일 탭이면 새 탭 대신 그 탭을 재사용
        # (시작 시 빈 탭 + CLI 로드로 탭이 둘로 늘어나는 것을 방지).
        if path_a or path_b:
            cur = self.tabs.currentWidget()
            if (isinstance(cur, DiffView)
                    and not cur.panel_a.typed_path() and not cur.panel_b.typed_path()):
                cur.load_pair(path_a, path_b, record=record)
                self._update_tab_title(cur)
                return cur

        view = DiffView(TabStatus(self.status))
        self._wire_diff_view(view)
        self._add_tab(view, view.tab_title())
        if path_a or path_b:
            view.load_pair(path_a, path_b, record=record)
            self._update_tab_title(view)
        return view

    def open_merge3(self, left: str = "", base: str = "", right: str = "",
                    result: str = "", record: bool = True):
        """3파일 비교 탭을 연다. 같은 (왼쪽, 가운데, 오른쪽, 결과) 탭이 있으면 그 탭으로.
        경로가 있고 지금 탭이 빈 파일 탭이면 그 자리를 3파일 화면으로 바꾼다(시작 시 빈 탭 +
        P4V 호출로 탭이 둘로 늘지 않게)."""
        from .diff3_view import Diff3View
        existing = self._find_merge3_tab(left, base, right, result)
        if existing is not None:
            self.tabs.setCurrentWidget(existing)
            return existing
        view = Diff3View(TabStatus(self.status))
        for p in view.panels.values():
            p.file_loaded.connect(lambda _p, v=view: self._update_tab_title(v))
        view.title_changed.connect(lambda v=view: self._update_tab_title(v))
        cur = self.tabs.currentWidget()
        if ((left or base or right) and isinstance(cur, DiffView)
                and not cur.panel_a.typed_path() and not cur.panel_b.typed_path()):
            idx = self.tabs.indexOf(cur)
            self.tabs.removeTab(idx)
            if hasattr(cur, "shutdown"):
                cur.shutdown()
            cur.deleteLater()
            self.tabs.insertTab(idx, view, view.tab_title())
            self._install_close_button(view)
            self._apply_tab_icon(view)
            self.tabs.setCurrentIndex(idx)
        else:
            self._add_tab(view, view.tab_title())
        if left or base or right:
            view.load3(left, base, right, result, record=record)
            self._update_tab_title(view)
        return view

    def _find_merge3_tab(self, left: str, base: str, right: str, result: str = ""):
        from .diff3_view import Diff3View
        if not (left or base or right):
            return None
        key = tuple(self._norm(p) for p in (left, base, right, result))
        for i in range(self.tabs.count()):
            w = self.tabs.widget(i)
            if isinstance(w, Diff3View):
                if tuple(self._norm(p) for p in (*w.paths(), w.result_path())) == key:
                    return w
        return None

    def _convert_to_folder(self, view: "DiffView", side: str, path: str):
        """파일 그리드 탭에 폴더가 들어오면 그 탭 자리를 폴더 비교 뷰로 교체한다."""
        from .folder_view import FolderCompareView
        idx = self.tabs.indexOf(view)
        if idx < 0:
            return
        other = view.panels["b" if side == "a" else "a"].typed_path()
        other = other if os.path.isdir(other) else ""      # 두 칸에 폴더를 적고 한 칸에서만 Enter 를 눌러도 둘 다 연다
        fv = FolderCompareView(TabStatus(self.status))
        fv.open_file_pair.connect(lambda a, b, _t: self.open_file_compare(a, b, record=False))
        fv.title_changed.connect(lambda v=fv: self._update_tab_title(v))
        fv.files_written.connect(self._on_files_written)
        self.tabs.removeTab(idx)
        self.tabs.insertTab(idx, fv, fv.tab_title())
        self._install_close_button(fv)
        self._apply_tab_icon(fv)
        self.tabs.setCurrentIndex(idx)
        view.shutdown()
        view.deleteLater()
        fv.set_folders(*((path, other) if side == "a" else (other, path)))
        self._update_tab_title(fv)

    def open_folder_compare(self, path_a: str = "", path_b: str = ""):
        """폴더 비교 탭을 연다. 동일 (A, B) 폴더 탭이 이미 있으면 그 탭으로 전환한다."""
        # FolderCompareView는 Step 4에서 추가 — 지연 import로 파일 비교 경로와 분리.
        from .folder_view import FolderCompareView

        existing = self._find_folder_tab(path_a, path_b)
        if existing is not None:
            self.tabs.setCurrentWidget(existing)
            return existing

        view = FolderCompareView(TabStatus(self.status))
        # 폴더 뷰에서 파일 더블클릭 → 파일 비교 탭 열기(중복 시 재사용).
        view.open_file_pair.connect(
            lambda a, b, _title: self.open_file_compare(a, b, record=False))
        view.title_changed.connect(lambda v=view: self._update_tab_title(v))
        view.files_written.connect(self._on_files_written)
        self._add_tab(view, view.tab_title())
        if path_a or path_b:
            view.set_folders(path_a, path_b)
            self._update_tab_title(view)
        return view

    # ── 탭 사이 알림 — 한 탭이 바꾼 파일을 다른 탭이 옛 상태로 들고 있지 않게 ─────────────

    def _on_tab_changed(self, _index: int):
        w = self.tabs.currentWidget()
        self.status.show_tab(getattr(w, "status", None))
        if w is not None and hasattr(w, "on_tab_shown"):
            w.on_tab_shown()
        self._refresh_read_only()

    def _on_app_state(self, state):
        if state == Qt.ApplicationActive:
            self._refresh_read_only()

    def _refresh_read_only(self):
        """보이는 탭의 '읽기 전용' 표시만 다시 본다 — 나머지는 그 탭을 앞에 놓을 때 본다."""
        w = self.tabs.currentWidget()
        if w is not None and hasattr(w, "refresh_read_only"):
            w.refresh_read_only()

    def _on_files_written(self, paths: list):
        """폴더 병합이 파일을 덮어썼다 — 그 파일을 연 파일 비교 탭에 알린다(검수 folder-04).
        준비가 없으면 그 탭이 다시 비교하고, 있으면 저장을 막고 다시 비교가 필요하다고 알린다."""
        norm = {self._norm(p) for p in paths if p}
        for i in range(self.tabs.count()):
            w = self.tabs.widget(i)
            if isinstance(w, DiffView):
                w.on_files_changed_outside(norm)

    def _on_file_saved(self, path: str, sender=None):
        """파일 비교 탭이 저장했다 — 그 파일이 든 폴더 비교 탭이 목록을 다시 판정하고(검수 gaps-04),
        같은 파일을 연 **다른** 파일 비교 탭은 폴더 병합 때와 같이 다시 비교하거나 다시 비교가 필요하다고
        알린다. 예전엔 그 탭이 낡은 값을 그대로 보여 주다 저장할 때에야 막혔다(검수 보완 F2)."""
        from .folder_view import FolderCompareView
        norm = {self._norm(path)} if path else set()
        for i in range(self.tabs.count()):
            w = self.tabs.widget(i)
            if isinstance(w, FolderCompareView):
                w.note_file_changed(path)
            elif isinstance(w, DiffView) and w is not sender and norm:
                w.on_files_changed_outside(norm)

    # ── 중복 탭 탐색 ──────────────────────────────────────────────────────────

    @staticmethod
    def _norm(path: str) -> str:
        return os.path.normcase(os.path.abspath(path)) if path else ""

    def _find_file_tab(self, path_a: str, path_b: str):
        """같은 (A, B) 파일 쌍의 DiffView 탭을 찾는다. 빈 경로면 중복 판단하지 않음."""
        if not path_a and not path_b:
            return None
        key = (self._norm(path_a), self._norm(path_b))
        for i in range(self.tabs.count()):
            w = self.tabs.widget(i)
            if isinstance(w, DiffView):
                wk = (self._norm(w.panel_a.get_path()), self._norm(w.panel_b.get_path()))
                if wk == key:
                    return w
        return None

    def _find_folder_tab(self, path_a: str, path_b: str):
        from .folder_view import FolderCompareView
        if not path_a and not path_b:
            return None
        key = (self._norm(path_a), self._norm(path_b))
        for i in range(self.tabs.count()):
            w = self.tabs.widget(i)
            if isinstance(w, FolderCompareView):
                wk = (self._norm(w.folder_a()), self._norm(w.folder_b()))
                if wk == key:
                    return w
        return None

    # ── 탭 닫기/제목 ──────────────────────────────────────────────────────────

    def _close_tab(self, index: int):
        # 탭이 하나뿐이면 닫지 않는다(✕ 도 숨김) — Ctrl+W 도 같다
        if self.tabs.count() <= 1:
            return
        w = self.tabs.widget(index)
        if w is not None and not self._confirm_close([w]):
            return                     # 아니요 — 탭과 병합 준비를 그대로 둔다
        self.tabs.removeTab(index)
        if w is not None:
            if hasattr(w, "shutdown"):
                w.shutdown()   # 실행 중 워커 안전 종료(크래시 방지)
            w.deleteLater()
        # 항상 최소 1개 유지 — 빈 화면 방지(기존엔 창=단일 뷰였음)
        if self.tabs.count() == 0:
            self._new_tab()
        self._sync_close_buttons()

    def closeEvent(self, event):
        """앱 종료 시 모든 탭의 실행 중 워커를 정리한 뒤 닫는다(QThread 파괴 크래시 방지)."""
        views = [self.tabs.widget(i) for i in range(self.tabs.count())]
        if not self._close_confirmed and not self._confirm_close(views, window=True):
            event.ignore()             # 아니요 — 창을 닫지 않는다
            return
        self._close_confirmed = False
        timer = getattr(self, "_update_wait_timer", None)
        if timer is not None:
            timer.stop()               # 저장이 끝나길 기다리던 업데이트 설치는 하지 않는다
        # 한 탭의 저장 결과 대화상자가 다른 탭의 대기 신호를 처리할 수 있다.
        for w in views:
            if hasattr(w, "_closing"):
                w._closing = True
        for w in views:
            if w is not None and hasattr(w, "shutdown"):
                w.shutdown()
        # 업데이트 워커(있으면)도 안전 종료.
        for attr in ("_update_check_worker", "_update_dl_worker"):
            uw = getattr(self, attr, None)
            if uw is not None:
                try:
                    uw.blockSignals(True)
                    if uw.isRunning():
                        uw.wait()
                except RuntimeError:
                    pass
        super().closeEvent(event)

    def is_writing(self) -> bool:
        """어느 탭이든 파일을 쓰는 중인가(저장 · 폴더 병합). 저장 질문에 적을 내용을 읽고 있는 3파일 저장도 센다 —
        사용자는 이미 [저장]을 눌렀는데 저장하지 않고 설치할지 묻게 된다."""
        return any(getattr(w, "_save_in_flight", False) or getattr(w, "_merging", False)
                   or getattr(w, "_save_waiting", None) is not None
                   for w in (self.tabs.widget(i) for i in range(self.tabs.count())))

    def confirm_update(self) -> bool:
        """업데이트를 설치하려면 앱을 닫아야 한다 — 창을 닫을 때와 같이 묻는다."""
        return self._confirm_close([self.tabs.widget(i) for i in range(self.tabs.count())],
                                   window=True, update=True)

    def _confirm_close(self, views, window: bool = False, update: bool = False) -> bool:
        """저장하지 않은 병합 준비(시트를 옮겨 둔 것 포함)나 P4V 결과가 있으면 닫기 전에 묻는다.
        예전엔 Ctrl+W·✕·창 닫기가 묻지 않고 버렸다(검수 tabs_loading-01). 창을 닫을 땐 한 번만 묻는다."""
        cells = tabs = 0
        p4v = 0
        unmerged = 0
        for v in views:
            n = v.pending_cells() if hasattr(v, "pending_cells") else 0
            if n:
                cells += n
                tabs += 1
            if hasattr(v, "result_unsaved") and v.result_unsaved():
                p4v += 1
            elif hasattr(v, "unmerged_unsaved"):
                # 저장한 뒤 병합을 푼 칸 — 준비 칸이 아니어도 파일에 아직 반영되지 않았다(검수 보완 2회차 F1)
                unmerged += v.unmerged_unsaved()
        if not cells and not p4v and not unmerged:
            return True
        lines = []
        if p4v:
            lines.append(confirm.P4V_UNSAVED)
        if cells:
            where = f"탭 {tabs}개에 " if window else ""
            lines.append(f"{where}저장하지 않은 병합 준비 셀이 {cells}개 있습니다.")
        if unmerged:
            lines.append(f"병합을 취소한 셀 {unmerged}개가 아직 파일에 저장되지 않았습니다. "
                         "저장된 파일에는 병합된 값이 유지됩니다.")
        lines.append("업데이트를 설치하면 프로그램이 다시 시작됩니다.\n저장하지 않고 설치하시겠습니까?" if update
                     else "저장하지 않고 닫으시겠습니까?")
        return confirm.ask_discard(self, "\n".join(lines),
                                   title="업데이트 설치" if update else "창 닫기" if window else "탭 닫기")

    def _update_tab_title(self, view: QWidget):
        # 탭 스트립의 라벨과 툴팁만 갱신 (타이틀바는 'ExcelMerge v<버전>'으로 고정).
        idx = self.tabs.indexOf(view)
        if idx < 0:
            return
        title = view.tab_title() if hasattr(view, "tab_title") else "탭"
        self.tabs.setTabText(idx, title.replace("&", "&&"))      # 하나면 단축키 표시로 읽혀 사라진다
        # 이름이 같은 파일을 비교한 탭은 전체 경로로 구분한다
        paths = view.tab_paths() if hasattr(view, "tab_paths") else ()
        self.tabs.setTabToolTip(idx, "\n".join(f"{name}: {os.path.abspath(p)}" for name, p in paths if p))
        self._apply_tab_icon(view)
