"""틀 고정 시험은 활성 탭의 비교 결과가 두 표에 반영된 뒤에 시작한다."""
from PyQt5.QtCore import QElapsedTimer, QEventLoop
from PyQt5.QtWidgets import QApplication


def wait_diff(win, timeout_ms=8000):
    view = win.tabs.currentWidget()
    worker = view._diff_worker
    previous = view._diff_matrix
    rows = len(view._raw_data["a"])
    timer = QElapsedTimer()
    timer.start()
    assert worker.wait(timeout_ms), "활성 탭 비교 시간 초과"
    # 스레드가 끝나도 완료 신호는 UI 큐에 남아 있을 수 있다. 재로딩 전 표는 제외한다.
    while True:
        QApplication.processEvents(QEventLoop.AllEvents)
        if (view._diff_matrix is not previous and len(view._diff_matrix) == rows
                and all(p.table._model.data_rows == rows for p in (view.panel_a, view.panel_b))):
            return
        assert timer.elapsed() < timeout_ms, f"비교 결과 반영 시간 초과 (기대 {rows}행)"
