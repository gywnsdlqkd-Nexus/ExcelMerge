"""뷰가 아직 기다리는 읽기 결과만 UI 스레드에 전달한다."""
from PyQt5.QtCore import QCoreApplication, QEvent, QThread


def connect_read(view, worker, current, done, *, error=None, progress=None, progress_n=None):
    worker.setParent(view)
    finished = False

    def guard(slot, terminal=False):
        def deliver(*args):
            nonlocal finished
            if not finished and not view._closing and current():
                finished = terminal
                slot(*args)
        return deliver

    worker.done.connect(guard(done, terminal=True))
    if error is not None:
        worker.error.connect(guard(error, terminal=True))
    if progress is not None:
        worker.progress.connect(guard(progress))
    if progress_n is not None:
        worker.progress_n.connect(guard(progress_n))
    worker.finished.connect(worker.deleteLater)


def finish_workers(view, save):
    view._closing = True
    view.status.discard_progress(view._read_owner)
    for worker in view.findChildren(QThread):
        if worker is save:
            continue
        worker.blockSignals(True)
        worker.requestInterruption()         # 값 외 차이 확인은 도중에 그만둔다
        worker.wait()
        # 워커의 파이썬 슬롯은 뷰를 참조한다. 종료 시 GUI 스레드에서 연결도 함께 정리한다.
        QCoreApplication.sendPostedEvents(worker, QEvent.MetaCall)
        QCoreApplication.sendPostedEvents(worker, QEvent.DeferredDelete)
    if save is not None:
        try:
            if save.isRunning():
                save.wait()
        except RuntimeError:
            pass   # 이미 끝나 deleteLater로 정리된 이전 저장
    if getattr(view, "_save_in_flight", False):
        # 저장 결과는 뷰의 Qt 슬롯으로 온다. 닫기 전에 그 수신자의 큐만 비운다.
        QCoreApplication.sendPostedEvents(view, QEvent.MetaCall)
