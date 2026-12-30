"""비교 뷰(DiffView/Diff3View/FolderCompareView) 공용 툴바 조각 — 찾기 박스·범례.

두 뷰가 거의 동일한 찾기 박스(검색란 + 대소문자/전체단어 토글 + 이전/다음 버튼)와
색 범례를 각자 인라인으로 중복 구성하던 것을 여기로 통합했다. 순수 위젯 구성만 담당하며,
동작(검색 로직)은 각 뷰의 콜백(on_goto)·상태에 위임한다.
"""
import re

from PyQt5.QtWidgets import QHBoxLayout, QLineEdit, QPushButton, QLabel, QShortcut, QSizePolicy, QSpacerItem
from PyQt5.QtCore import Qt, QSize
from PyQt5.QtGui import QKeySequence

from .theme import ui_font
from .widgets import make_find_icon

# '변경점만 보기' — 2파일 · 3파일 공용
DIFF_ONLY_TIP = ("변경된 행만 표시 / 전체 표시 전환 (Ctrl+D)\n"
                 "변경이 없는 시트에서는 값 외 차이가 있는 행을 표시합니다.")

_FORMULA_TIP = ("수식 포함 병합 / 계산된 값만 병합 전환\n"
                "켜짐: 수식 셀을 수식으로 저장하고, 참조를 저장할 파일의 행과 열에 맞춥니다.\n"
                "{same}\n"
                "꺼짐: 수식 셀을 계산된 값으로 저장합니다.")
FORMULA_TIP2 = _FORMULA_TIP.format(same="값은 같고 수식이 다른 셀도 병합할 수 있습니다.")
FORMULA_TIP3 = _FORMULA_TIP.format(same="값은 같고 수식이 다른 셀은 병합되지 않습니다.")

_CASE_TIP = ("대소문자 무시 (Ignore case)\n"
             "켜짐: 대소문자를 구분하지 않고 검색\n"
             "꺼짐: 대소문자가 정확히 일치할 때만 검색")
_WORD_TIP = ("전체 단어 일치 (Match whole word only)\n"
             "켜짐: 검색어가 독립된 단어로 존재할 때만 찾음\n"
             "꺼짐: 부분 문자열도 찾음")


def make_find_matcher(term: str, ignore_case: bool, whole_word: bool):
    """검색 옵션(대소문자 무시/전체 단어)에 맞는 판별 함수 — 2파일·3파일 화면 공용."""
    if whole_word:
        # \b는 검색어가 특수문자로 시작/끝나면 동작하지 않으므로 lookaround 사용
        flags = re.IGNORECASE if ignore_case else 0
        pat = re.compile(r"(?<!\w)" + re.escape(term) + r"(?!\w)", flags)
        return lambda text: pat.search(text) is not None
    if ignore_case:
        needle = term.casefold()
        return lambda text: needle in text.casefold()
    return lambda text: term in text


def build_find_box(owner, placeholder: str, on_goto, edit_tooltip: str,
                   with_word: bool = True) -> QHBoxLayout:
    """공용 찾기 박스를 만들고 위젯을 owner 속성으로 노출한다.

    owner.find_edit / find_case_btn / (with_word면) find_word_btn / find_prev_btn /
    find_next_btn 를 세팅하고, 검색란 Enter·Shift+Enter 및 이전/다음 버튼을 on_goto(±1)에 배선.
    반환: 툴바에 addLayout 할 QHBoxLayout.
    """
    box = QHBoxLayout()
    box.setSpacing(4)

    edit = QLineEdit()
    edit.setObjectName("find_edit")
    edit.setPlaceholderText(placeholder)
    edit.setFixedHeight(36)
    edit.setMinimumWidth(120)           # 창이 좁으면 줄어든다 — 고정 폭이면 논리 폭 1280 화면에 창이 들어가지 않는다
    edit.setMaximumWidth(200)
    edit.setFont(ui_font(10))
    edit.setClearButtonEnabled(True)
    edit.setEnabled(False)
    edit.setToolTip(edit_tooltip)
    edit.returnPressed.connect(lambda: on_goto(+1))
    sc = QShortcut(QKeySequence("Shift+Return"), edit)
    sc.setContext(Qt.WidgetShortcut)
    sc.activated.connect(lambda: on_goto(-1))
    box.addWidget(edit)
    owner.find_edit = edit
    owner._find_prev_shortcut = sc   # QShortcut 참조 유지(GC 방지)

    def _btn(kind: str, tip: str, checkable: bool) -> QPushButton:
        b = QPushButton()
        b.setObjectName("find_btn")
        b.setFixedSize(36, 36)
        b.setIcon(make_find_icon(kind))
        b.setIconSize(QSize(22, 22))
        b.setCheckable(checkable)
        b.setEnabled(False)
        b.setToolTip(tip)
        # 툴바 버튼은 키보드 포커스를 가져가지 않는다 — 한 번 누르면 포커스가 버튼에
        # 눌러앉아 PageUp/PageDown·방향키가 표에 닿지 않는다(보고된 버그).
        b.setFocusPolicy(Qt.NoFocus)
        box.addWidget(b)
        return b

    owner.find_case_btn = _btn("case", _CASE_TIP, True)
    owner.find_case_btn.setChecked(True)
    if with_word:
        owner.find_word_btn = _btn("word", _WORD_TIP, True)
    owner.find_prev_btn = _btn("prev", "이전 찾기 (Shift+Enter)", False)
    owner.find_prev_btn.clicked.connect(lambda: on_goto(-1))
    owner.find_next_btn = _btn("next", "다음 찾기 (Enter)", False)
    owner.find_next_btn.clicked.connect(lambda: on_goto(+1))
    return box


def add_legend(toolbar: QHBoxLayout, entries) -> None:
    """(label, QColor) 목록을 색 스와치 + 라벨로 toolbar 에 추가."""
    for lbl, color in entries:
        dot = QLabel("  ")
        dot.setFixedSize(20, 20)
        dot.setStyleSheet(
            f"background:{color.name()}; border:1px solid #aaa; border-radius:3px;")
        txt = QLabel(lbl)
        txt.setFont(ui_font(9))
        toolbar.addWidget(dot)
        toolbar.addWidget(txt)
        # 창이 좁으면 먼저 줄어드는 간격 — 고정 간격이면 논리 폭 1280 화면에 3파일 창이 들어가지 않는다
        toolbar.addSpacerItem(QSpacerItem(8, 0, QSizePolicy.Maximum, QSizePolicy.Minimum))
