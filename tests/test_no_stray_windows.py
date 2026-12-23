# -*- coding: utf-8 -*-
"""비교 탭을 열 때 본창 말고 다른 창이 뜨지 않는다.

부모를 받기 전의 위젯을 setVisible(True) 로 보이면 독립 창으로 떴다가 사라진다. 파일을 여러 쌍 열면 제목 없는
작은 창이 그 수만큼 깜빡였다."""
from PyQt5.QtCore import QEvent, QObject
from PyQt5.QtWidgets import QApplication, QWidget


class _Shown(QObject):
    def __init__(self):
        super().__init__()
        self.tops = []

    def eventFilter(self, obj, ev):
        if ev.type() == QEvent.Show and isinstance(obj, QWidget) and obj.isWindow():
            self.tops.append(type(obj).__name__)
        return False


def test_opening_tabs_shows_only_the_main_window():
    from excelmerge.main_window import MainWindow
    app = QApplication.instance() or QApplication([])
    seen = _Shown()
    app.installEventFilter(seen)
    win = None
    try:
        win = MainWindow()
        win.open_file_compare("", "")
        win.open_merge3("", "", "")
        assert seen.tops == []
        win.show()
        win.open_file_compare("", "")
        app.processEvents()
        assert seen.tops == ["MainWindow"]
    finally:
        app.removeEventFilter(seen)
        if win is not None:
            win.close()
            win.deleteLater()
            app.processEvents()
