"""상태바 — 텍스트 메시지 + 우측 진행률 바.

창의 상태바(StatusBar)는 하나고, 탭은 저마다 TabStatus 를 받아 쓴다. TabStatus 는 그 탭의 문구와
막대를 기억하다가 앞에 있을 때만 창의 상태바에 그린다 — 뒤 탭의 읽기 · 비교 · 저장이 앞 탭의 문구를
덮지 않고, 탭을 바꾸면 그 탭의 마지막 문구가 나온다. 창 전체의 안내(업데이트)는 StatusBar 에 바로 쓴다.
둘 다 같은 API 를 쓴다:

    status.showMessage(message)
    status.set_progress(done, total)   # total>0 확정, total<=0 바쁨(불확정)
    status.begin_busy()                # 불확정 진행 시작
    status.end_progress()              # 바 숨김

진행률 바는 `addPermanentWidget` 로 우측에 얹은 숨김 위젯이며, 필요할 때만 표시된다.
(업데이터의 QProgressDialog `_prog` 패턴과 동일한 확정/불확정 전환 규칙.)

창보다 긴 문구는 오른쪽이 잘리므로 문구 전체를 항목마다 한 줄씩 툴팁에 둔다.
"""
import html

from PyQt5.QtCore import QObject, pyqtSignal
from PyQt5.QtWidgets import QStatusBar, QProgressBar


class TabStatus(QObject):
    """탭 하나의 상태바. 작업 소유자(owner) 규칙은 StatusBar 와 같다."""
    messageChanged = pyqtSignal(str)

    def __init__(self, bar):
        super().__init__()
        self._window_bar = bar
        self._text = ""
        self.progress = None             # (done, total). 막대가 없으면 None
        self._message_owner = self._bar_owner = None

    def _front(self) -> bool:
        return self._window_bar.front is self

    def currentMessage(self) -> str:
        return self._text

    def showMessage(self, message, *, owner=None):
        self._message_owner = owner
        changed, self._text = message != self._text, message
        if self._front():
            self._window_bar.showMessage(message)
        if changed:
            self.messageChanged.emit(message)

    def clearMessage(self):
        self.showMessage("")

    def discard_progress(self, owner):
        self.end_progress(owner=owner)
        if self._message_owner is owner:
            self.clearMessage()

    def set_progress(self, done, total, *, owner=None):
        self._bar_owner, self.progress = owner, (done, total)
        if self._front():
            self._window_bar.set_progress(done, total)

    def begin_busy(self, *, owner=None):
        self.set_progress(0, 0, owner=owner)

    def end_progress(self, *, owner=None):
        if self._bar_owner is not owner:
            return
        self._bar_owner = self.progress = None
        if self._front():
            self._window_bar.end_progress()


class StatusBar(QStatusBar):
    def __init__(self, parent=None):
        super().__init__(parent)
        self._bar = QProgressBar(self)
        self._bar.setFixedWidth(180)
        self._bar.setMaximumHeight(14)
        self._bar.setTextVisible(False)
        self._bar.hide()
        self.addPermanentWidget(self._bar)
        self._message_owner = self._bar_owner = None
        self.front = None                # 앞에 있는 탭의 TabStatus
        self.messageChanged.connect(self._on_message_changed)

    def show_tab(self, tab):
        """앞 탭이 바뀌었다 — 그 탭의 문구와 막대로 바꾼다."""
        if tab is self.front:
            return
        self.front = tab
        self.showMessage(tab.currentMessage() if tab else "")
        if tab and tab.progress:
            self.set_progress(*tab.progress)
        else:
            self.end_progress()

    def _on_message_changed(self, message: str):
        if not message and self.front and self.front.currentMessage():
            self.showMessage(self.front.currentMessage())     # 창 전체의 안내가 지워졌다 — 탭의 문구를 되살린다
            return
        lines = [html.escape(p.strip()) for p in message.split("  | ") if p.strip()]
        self.setToolTip(f"<qt>{'<br>'.join(lines)}</qt>" if lines else "")

    def showMessage(self, message, msecs=0, *, owner=None):
        # 같은 문구로 갱신하면 messageChanged가 발생하지 않으므로 호출 때 소유자를 바꾼다.
        self._message_owner = owner
        super().showMessage(message, msecs)

    def discard_progress(self, owner):
        """해당 작업의 표시만 지운다. 문구와 막대는 서로 다른 작업의 것일 수 있다."""
        self.end_progress(owner=owner)
        if self._message_owner is owner:
            self._message_owner = None
            self.clearMessage()

    def set_progress(self, done: int, total: int, *, owner=None):
        """확정(total>0) 또는 바쁨(total<=0) 진행률 표시. 자동으로 바를 보인다."""
        self._bar_owner = owner
        if total and total > 0:
            self._bar.setMaximum(int(total))
            self._bar.setValue(max(0, min(int(done), int(total))))
        else:
            self._bar.setMaximum(0)   # 불확정("바쁨") 애니메이션
        if self._bar.isHidden():
            self._bar.show()

    def begin_busy(self, *, owner=None):
        """전체량을 모르는 작업 — 불확정 진행 바를 켠다."""
        self.set_progress(0, 0, owner=owner)

    def end_progress(self, *, owner=None):
        """작업이 끝나도 다른 작업이 갱신한 막대는 유지한다."""
        if self._bar_owner is not owner:
            return
        self._bar_owner = None
        self._bar.reset()
        self._bar.hide()
