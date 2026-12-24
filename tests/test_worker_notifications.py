import threading

import pytest
from PyQt5.QtWidgets import QMessageBox

from excelmerge import diff3_workers, workers
from excelmerge.diff3_view import Diff3View
from excelmerge.diff_view import DiffView
from excelmerge.loaders import load_values_any
from excelmerge.main_window import MainWindow
from excelmerge.statusbar import StatusBar
from test_worker_matrix_delivery import start_load


@pytest.fixture
def inputs(tmp_path):
    result = []
    for n in range(3):
        p = tmp_path / f"{n}.csv"
        p.write_text(f"ID,V\n1,{n}\n", encoding="utf-8")
        result.append(str(p))
    return result


@pytest.mark.parametrize("kind", ["preview", "pair", "triple"])
@pytest.mark.parametrize("action", ["supersede", "tab", "window", "active"])
def test_load_notifications(qapp, inputs, monkeypatch, kind, action):
    win = MainWindow()
    status = StatusBar()
    view = (Diff3View if kind == "triple" else DiffView)(status)
    win.tabs.addTab(view, "load")
    entered, resume = threading.Event(), threading.Event()
    critical, messages, numeric = [], [], []
    status.messageChanged.connect(messages.append)
    monkeypatch.setattr(status, "set_progress", lambda n, total, **kw: numeric.append(n))
    monkeypatch.setattr(QMessageBox, "critical", lambda parent, title, text: critical.append(text))

    def delayed(path, progress, *args, **kwargs):
        if path == inputs[0] and not entered.is_set():
            entered.set()
            assert resume.wait(10)
            progress(7654321, 7654321)
            raise ValueError("obsolete sentinel")
        return load_values_any(path, None, *args, **kwargs)

    monkeypatch.setattr(diff3_workers if kind == "triple" else workers, "load_values_any", delayed)
    try:
        old = start_load(view, kind, inputs)
        assert entered.wait(5)
        if action == "supersede":
            assert start_load(view, kind, inputs).wait(5000)
            qapp.processEvents()
            if kind != "preview":
                assert view._diff_worker.wait(5000)
                qapp.processEvents()
        resume.set()
        assert old.wait(5000)
        if action == "tab":
            win._close_tab(win.tabs.indexOf(view))
        elif action == "window":
            win.close()
        qapp.processEvents()
        active = action == "active"
        assert any("불러오지 못했습니다" in msg for msg in messages) == active
        assert len(critical) == int(active)
        if active:
            head = ("왼쪽" if kind == "triple" else "A") + " 파일을 불러오지 못했습니다"
            assert critical == [f"{head}.\n{inputs[0]}\n\n오류 정보: ValueError: obsolete sentinel"]
            assert status.currentMessage() == f"{head}: 0.csv"
        if not active:
            assert all("7,654,321" not in msg for msg in messages)
            assert 7654321 not in numeric
    finally:
        resume.set()
        win.close()
        win.deleteLater()


@pytest.mark.parametrize("kind", ["preview", "pair"])
@pytest.mark.parametrize("newer", ["none", "message", "other-tab"])
def test_close_visible_read_progress(qapp, inputs, monkeypatch, kind, newer):
    win = MainWindow()
    remaining = win.tabs.currentWidget()
    win._new_tab()
    closing = win.tabs.currentWidget()
    status = win.status
    entered, resume = threading.Event(), threading.Event()

    def held(path, progress, *args, **kwargs):
        if path == inputs[0]:
            progress(3, 10)
            entered.set()
            assert resume.wait(10)
        return [["ID", "V"], ["1", "a"]]

    monkeypatch.setattr(workers, "load_values_any", held)
    try:
        worker = start_load(closing, kind, inputs)
        assert entered.wait(5)
        qapp.processEvents()
        assert "불러오는 중" in status.currentMessage() and not status._bar.isHidden()
        if newer == "other-tab":             # 뒤 탭의 읽기 — 닫기 전까지는 앞 탭의 문구가 그대로다
            shown = status.currentMessage()
            entered.clear()
            start_load(remaining, "preview", inputs)
            assert entered.wait(5)
            qapp.processEvents()
            assert "불러오는 중" in remaining.status.currentMessage()
            assert status.currentMessage() == shown
        elif newer == "message":
            remaining.status.showMessage("새 안내")
        expected = remaining.status.currentMessage()

        # 종료 절차에서 대기할 때만 읽기를 풀어 기존 표시와 뒤늦은 알림을 함께 검사한다.
        wait = worker.wait

        def finish():
            resume.set()
            return wait(5000)

        monkeypatch.setattr(worker, "wait", finish)
        win._close_tab(win.tabs.indexOf(closing))
        assert resume.is_set()
        assert status.currentMessage() == expected
        assert status._bar.isHidden() == (newer != "other-tab")
        if newer == "other-tab":
            assert status._bar.value() == 3
        else:
            qapp.processEvents()
            assert status.currentMessage() == expected and status._bar.isHidden()
    finally:
        resume.set()
        win.close()
        win.deleteLater()


@pytest.mark.parametrize("failure", [False, True])
def test_preview_result_keeps_other_tabs_progress(qapp, inputs, monkeypatch, failure):
    win = MainWindow()
    first = win.tabs.currentWidget()
    other = win._new_tab()                   # 앞에 놓인다 — first 는 뒤에서 읽는다
    monkeypatch.setattr(QMessageBox, "critical", lambda *args: None)
    entered = [threading.Event(), threading.Event()]
    resume = [threading.Event(), threading.Event()]

    def load(path, progress, *args, **kwargs):
        i = inputs.index(path)
        progress((11, 33)[i], 100)
        entered[i].set()
        assert resume[i].wait(10)
        if i == 0 and failure:
            raise ValueError("preview sentinel")
        return [["ID", "V"], ["1", "a"]]

    monkeypatch.setattr(workers, "load_values_any", load)
    try:
        a = start_load(first, "preview", inputs)
        assert entered[0].wait(5)
        qapp.processEvents()
        assert first.status.progress == (11, 100) and win.status._bar.isHidden()
        b = start_load(other, "preview", [inputs[1], inputs[0], inputs[2]])
        assert entered[1].wait(5)
        qapp.processEvents()
        assert win.status._bar.value() == 33
        resume[0].set()
        assert a.wait(5000)
        qapp.processEvents()
        assert b.isRunning()
        assert not win.status._bar.isHidden() and win.status._bar.value() == 33
        if failure:
            assert "A 파일을 불러오지 못했습니다: 0.csv" in first.status.currentMessage()
            assert "불러오지 못했습니다" not in win.status.currentMessage()
        else:
            assert first._preview_data["a"]
        resume[1].set()
        assert b.wait(5000)
        qapp.processEvents()
        assert win.status._bar.isHidden()
    finally:
        for event in resume:
            event.set()
        win.close()
        win.deleteLater()


@pytest.mark.parametrize("view_type", [DiffView, Diff3View])
def test_read_error_keeps_save_bar_and_reports_error(qapp, monkeypatch, view_type):
    status = StatusBar()
    view = view_type(status)
    errors = []
    monkeypatch.setattr(QMessageBox, "critical", lambda *args: errors.append(args[-1]))
    try:
        status.begin_busy(owner=view._save_owner)
        view._on_error("read sentinel")
        assert errors == ["작업을 완료하지 못했습니다.\n\nread sentinel"]
        assert not status._bar.isHidden() and status._bar.maximum() == 0
        status.discard_progress(view._save_owner)
        assert status._bar.isHidden()
        assert status.currentMessage() == "오류: read sentinel"
    finally:
        view.shutdown()
        view.deleteLater()


@pytest.mark.parametrize("action", ["folder", "close-all"])
def test_queued_error_during_tab_teardown(qapp, inputs, tmp_path, monkeypatch, action):
    win = MainWindow()
    first = win.tabs.currentWidget()
    view = DiffView(win.status)
    win.tabs.addTab(view, "second")
    dialogs = []
    monkeypatch.setattr(QMessageBox, "critical", lambda *args: dialogs.append(args[-1]))

    def fail(*args, **kwargs):
        raise ValueError("closed tab sentinel")

    monkeypatch.setattr(workers, "load_values_any", fail)
    try:
        assert start_load(view, "pair", inputs).wait(5000)
        if action == "folder":
            win._convert_to_folder(view, "a", str(tmp_path))
        else:
            close_first = first.shutdown

            def close_with_events():
                # 첫 탭의 저장 결과 알림처럼 닫는 도중 이벤트가 처리되는 경우.
                qapp.processEvents()
                close_first()

            monkeypatch.setattr(first, "shutdown", close_with_events)
            win.close()
        qapp.processEvents()
        assert not dialogs
    finally:
        win.close()
        win.deleteLater()


@pytest.mark.parametrize("kind", ["preview", "pair", "triple"])
def test_progress_after_terminal_delivery(qapp, inputs, monkeypatch, kind):
    status = StatusBar()
    view = (Diff3View if kind == "triple" else DiffView)(status)
    counts = []
    monkeypatch.setattr(status, "set_progress", lambda n, total, **kw: counts.append(n))
    try:
        w = start_load(view, kind, inputs)
        assert w.wait(5000)
        # 먼저 도착한 완료 뒤에 같은 워커의 진행 메시지를 큐에 넣는다.
        t = threading.Thread(target=lambda: w.progress.emit("late progress"))
        t.start()
        t.join()
        if kind != "triple":
            t = threading.Thread(target=lambda: w.progress_n.emit(7654321, 7654321))
            t.start()
            t.join()
        messages = []
        status.messageChanged.connect(messages.append)
        qapp.processEvents()
        assert "late progress" not in messages
        assert 7654321 not in counts
    finally:
        view.shutdown()
        view.deleteLater()


@pytest.mark.parametrize("kind", ["pair", "triple"])
@pytest.mark.parametrize("failure", [False, True])
@pytest.mark.parametrize("action", ["window", "blank", "other", "message"])
def test_shutdown_delivers_running_save(qapp, tmp_path, monkeypatch, kind, failure, action):
    from excelmerge.constants import DIR_A2B
    from test_diff3_view import _open, _wait, _xlsx

    win = MainWindow()
    other = win.tabs.currentWidget()
    if action != "window":
        win._new_tab()  # 먼저 빈 탭을 남겨 둔다.
    entered, resume = threading.Event(), threading.Event()
    messages = []
    monkeypatch.setattr(QMessageBox, "information", lambda _, title, msg: messages.append(title))
    monkeypatch.setattr(QMessageBox, "critical", lambda _, title, msg: messages.append(msg))

    def write(*args, **kwargs):
        entered.set()
        assert resume.wait(10)
        if failure:
            raise OSError("save sentinel")
        return 1

    try:
        if kind == "triple":
            view, *_ = _open(win, tmp_path)
            view._auto_merge()
            monkeypatch.setattr(diff3_workers, "write_merge3", write)
            view._save()
            worker = view._merge_worker
        else:
            paths = [_xlsx(tmp_path / f"{n}.xlsx", {"S": [["ID", "V"], ["1", str(n)]]})
                     for n in (1, 2)]
            view = win.open_file_compare(*paths)
            assert _wait(lambda: bool(view._diff_matrix))
            view._staged[(1, 1)] = DIR_A2B
            monkeypatch.setattr(workers, "_write_patches_to_file", write)
            view._save_staged("b")
            worker = view._staged_merge_worker
        assert entered.wait(5)
        assert win.status.currentMessage() == "저장 중..."
        assert not win.status._bar.isHidden()
        if action == "other":
            other._read_message("다른 탭 로딩 중")
            other._read_progress(61, 100)
            assert win.status.currentMessage() == "저장 중..."
        elif action == "message":
            view.status.showMessage("새 안내")
        wait = worker.wait

        def finish():
            resume.set()
            return wait(5000)

        monkeypatch.setattr(worker, "wait", finish)
        if action == "window":
            win.close()
        else:
            win._close_tab(win.tabs.indexOf(view))
        assert not view._save_in_flight
        qapp.processEvents()
        assert len(messages) == 1
        if failure:
            assert "save sentinel" in messages[0]
            assert "파일을 저장하지 못했습니다" in view.status.currentMessage()
        else:
            assert messages == ["저장 완료"]
            assert view.status.currentMessage() == ("새 안내" if action == "message" else "")
        if action != "window":               # 닫은 뒤에는 다음 탭의 문구가 나온다
            assert win.tabs.currentWidget() is other
            assert win.status.currentMessage() == other.status.currentMessage() != ""
        if action == "other":
            assert not win.status._bar.isHidden() and win.status._bar.value() == 61
        else:
            assert win.status._bar.isHidden()
    finally:
        resume.set()
        win.close()
        win.deleteLater()
