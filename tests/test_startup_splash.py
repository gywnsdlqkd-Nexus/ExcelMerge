# -*- coding: utf-8 -*-
"""시작 화면(그림만)을 먼저 띄우고 본 창은 이벤트 루프가 돈 뒤에 만든다.

실제 Windows 화면에서 본 창(MainWindow)을 만드는 데 3초 넘게 걸린다(그중 약 2.5초는
첫 글꼴 사용과 첫 버튼 크기 계산에서 Windows·Qt 가 기다리는 시간). 그래서 진입점은
그림만 있는 시작 화면을 바로 띄우고, 본 창은 QTimer.singleShot(0, …) 에서 만든다.

이 파일이 고정하는 것:
- 커맨드라인 경로(P4V -s/-d/-b/-r, 위치 인자 2·3개, 파일·폴더)가 예전과 같은 탭으로 열린다.
- 본 창은 이벤트 루프 안에서, 시작 화면이 보이는 동안 만들어지고, 창이 뜬 뒤 시작 화면이 닫힌다.
- 선로드·업데이트 표시 조회는 예전처럼 창을 띄운 **뒤에**, 그 순서로 돈다.
- 본 창을 만들다 예외가 나면 예전처럼 main() 밖으로 나간다(시작 화면만 남지 않는다).
- 자체 점검(--selfcheck)은 시작 화면 없이 예전 그대로 끝난다.
"""
import json
import os
import subprocess
import sys
import textwrap

import pytest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)


# ── 1. 커맨드라인 → 탭 (프로세스 안, Qt 없이) ─────────────────────────────

class _Recorder:
    def __init__(self):
        self.calls = []

    def open_file_compare(self, path_a="", path_b=""):
        self.calls.append(("file", path_a, path_b))

    def open_folder_compare(self, path_a="", path_b=""):
        self.calls.append(("folder", path_a, path_b))

    def open_merge3(self, left="", base="", right="", result=""):
        self.calls.append(("merge3", left, base, right, result))


@pytest.fixture
def paths(tmp_path):
    p = {}
    for name in ("a.xlsx", "b.xlsx", "base.xlsx"):
        f = tmp_path / name
        f.write_bytes(b"x")
        p[name] = str(f)
    for name in ("dirA", "dirB"):
        d = tmp_path / name
        d.mkdir()
        p[name] = str(d)
    p["missing1"] = str(tmp_path / "nope1.xlsx")
    p["missing2"] = str(tmp_path / "nope2.xlsx")
    p["result"] = str(tmp_path / "merged.xlsx")
    return p


# (인자, 기대 호출) — 없는 경로도 넘겨, 무엇을 열지 못했는지 화면이 알리게 한다.
CASES = [
    ("no args", [], []),
    ("p4v diff", ["-s", "a.xlsx", "-d", "b.xlsx"], [("file", "a.xlsx", "b.xlsx")]),
    ("two positional files", ["a.xlsx", "b.xlsx"], [("file", "a.xlsx", "b.xlsx")]),
    ("one file", ["a.xlsx"], [("file", "a.xlsx", "")]),
    ("only -d file", ["-d", "b.xlsx"], [("file", "", "b.xlsx")]),
    ("two folders", ["dirA", "dirB"], [("folder", "dirA", "dirB")]),
    ("folder and file", ["dirA", "b.xlsx"], [("folder", "dirA", "b.xlsx")]),
    ("file and folder", ["a.xlsx", "dirB"], [("folder", "a.xlsx", "dirB")]),
    ("p4v merge", ["-b", "base.xlsx", "-s", "a.xlsx", "-d", "b.xlsx", "-r", "result"],
     [("merge3", "a.xlsx", "base.xlsx", "b.xlsx", "result")]),
    ("three positional (WinMerge order)", ["a.xlsx", "base.xlsx", "b.xlsx"],
     [("merge3", "a.xlsx", "base.xlsx", "b.xlsx", "")]),
    ("merge with missing files still opens merge3", ["-b", "missing1", "-s", "a.xlsx", "-d", "missing2"],
     [("merge3", "a.xlsx", "missing1", "missing2", "")]),
    ("missing files", ["missing1", "missing2"], [("file", "missing1", "missing2")]),
    ("one missing file", ["a.xlsx", "missing2"], [("file", "a.xlsx", "missing2")]),
    ("missing folder", ["dirA", "missing2"], [("folder", "dirA", "missing2")]),
    ("no file on one side", ["-s", "nul", "-d", "b.xlsx"], [("file", "", "b.xlsx")]),
    ("no file on one side (device path)", ["a.xlsx", r"\\.\NUL"], [("file", "a.xlsx", "")]),
    ("no file on one side (posix)", ["/dev/null", "b.xlsx"], [("file", "", "b.xlsx")]),
    ("no file on both sides", ["nul", "NUL"], []),
    ("unknown flags are ignored", ["--foo", "a.xlsx", "b.xlsx"], [("file", "a.xlsx", "b.xlsx")]),
]


def _resolve(seq, paths):
    return [paths.get(x, x) for x in seq]


@pytest.mark.parametrize("label,argv,expected", CASES, ids=[c[0] for c in CASES])
def test_command_line_opens_the_same_tab_as_before(label, argv, expected, paths):
    import excel_diff_merge as e
    rec = _Recorder()
    e._apply_command_line(rec, _resolve(argv, paths))
    want = [tuple([c[0]] + _resolve(list(c[1:]), paths)) for c in expected]
    assert rec.calls == want


def test_command_line_reads_sys_argv_by_default(monkeypatch, paths):
    import excel_diff_merge as e
    monkeypatch.setattr(sys, "argv", ["ExcelMerge.exe", "-s", paths["a.xlsx"], "-d", paths["b.xlsx"]])
    rec = _Recorder()
    e._apply_command_line(rec)
    assert rec.calls == [("file", paths["a.xlsx"], paths["b.xlsx"])]


# ── 2. 시작 화면 자체 ─────────────────────────────────────────────────────

def test_splash_is_a_picture_without_text(qapp):
    """시작 화면은 앱 아이콘 그림만 — 글자를 쓰면 첫 글꼴 대기(약 1초)에 걸린다."""
    import excel_diff_merge as e
    from PyQt5.QtWidgets import QSplashScreen
    from excelmerge.theme import load_app_icon
    old = qapp.windowIcon()
    qapp.setWindowIcon(load_app_icon())
    try:
        splash = e._show_splash(qapp)
        assert isinstance(splash, QSplashScreen)
        try:
            assert not splash.pixmap().isNull()
            assert splash.message() == ""
            assert splash.pixmap().width() <= e._SPLASH_SIZE
            assert splash.isVisible()
        finally:
            splash.close()
            splash.deleteLater()
            qapp.processEvents()
    finally:
        qapp.setWindowIcon(old)


def test_no_icon_means_no_splash(qapp):
    """그림을 못 구하면 시작 화면 없이 진행한다(예전과 같은 시작)."""
    import excel_diff_merge as e
    from PyQt5.QtGui import QIcon
    old = qapp.windowIcon()
    qapp.setWindowIcon(QIcon())
    try:
        assert e._show_splash(qapp) is None
    finally:
        qapp.setWindowIcon(old)


# ── 3. 진입점 main() 전체 (새 프로세스, 화면 없이) ─────────────────────────

_CHILD = r'''
import json, os, sys
os.environ["APPDATA"] = APPDATA
from PyQt5.QtCore import QThread, QTimer
from PyQt5.QtWidgets import QApplication, QSplashScreen, QWidget
import excel_diff_merge as e
import excelmerge.crashlog
import excelmerge.loaders

rec = []
excelmerge.crashlog.install = lambda: None   # 오류 창(QMessageBox)이 시험을 막지 않게
excelmerge.loaders.warm_fallback_readers = lambda: rec.append(["warm"])


def splash_visible():
    return [w.isVisible() for w in QApplication.topLevelWidgets() if isinstance(w, QSplashScreen)]


class FakeWin(QWidget):
    def __init__(self):
        super().__init__()
        rec.append(["init", QThread.currentThread().loopLevel(), splash_visible()])
        if MODE == "raise":
            raise RuntimeError("boom-at-start")

    def open_file_compare(self, a="", b=""):
        rec.append(["file", a, b])

    def open_folder_compare(self, a="", b=""):
        rec.append(["folder", a, b])

    def open_merge3(self, left="", base="", right="", result=""):
        rec.append(["merge3", left, base, right, result])

    def _probe_updates(self):
        rec.append(["probe", self.isVisible(), splash_visible()])
        QTimer.singleShot(0, QApplication.instance().quit)


if MODE == "selfcheck":
    e._selfcheck.requested = lambda: True
    def fake_selfcheck():
        rec.append(["selfcheck", QApplication.instance() is None])
        return 0
    e._selfcheck.main = fake_selfcheck
elif MODE != "real":
    e.MainWindow = FakeWin
else:
    from excelmerge.main_window import MainWindow
    def probe(self):
        rec.append(["probe", self.isVisible(), splash_visible(), self.windowTitle().startswith("ExcelMerge")])
        QTimer.singleShot(0, QApplication.instance().quit)
    MainWindow._probe_updates = probe   # 네트워크 조회 대신 기록만

sys.argv = ["excel_diff_merge.py"] + ARGS
try:
    e.main()
except SystemExit as x:
    rec.append(["exit", x.code])
except Exception as x:
    rec.append(["raised", type(x).__name__, str(x), splash_visible()])
print("REC=" + json.dumps(rec))
'''


def _run_main(tmp_path, mode, args):
    appdata = tmp_path / "appdata"
    appdata.mkdir(exist_ok=True)
    code = ("APPDATA = %r\nMODE = %r\nARGS = %r\n" % (str(appdata), mode, list(args))) + _CHILD
    env = {**os.environ,
           "QT_QPA_PLATFORM": "offscreen",
           "APPDATA": str(appdata),
           "PYTHONPATH": os.pathsep.join(p for p in sys.path if p)}
    out = subprocess.run([sys.executable, "-X", "utf8", "-c", code], capture_output=True,
                         text=True, encoding="utf-8", errors="replace", cwd=ROOT, env=env,
                         timeout=120)
    lines = [l for l in out.stdout.splitlines() if l.startswith("REC=")]
    assert lines, "child printed no record:\n" + out.stdout + out.stderr
    return json.loads(lines[-1][4:]), out


MAIN_CASES = [
    ("no args", [], []),
    ("p4v diff", ["-s", "a.xlsx", "-d", "b.xlsx"], [["file", "a.xlsx", "b.xlsx"]]),
    ("two folders", ["dirA", "dirB"], [["folder", "dirA", "dirB"]]),
    ("p4v merge", ["-b", "base.xlsx", "-s", "a.xlsx", "-d", "b.xlsx", "-r", "result"],
     [["merge3", "a.xlsx", "base.xlsx", "b.xlsx", "result"]]),
]


@pytest.mark.parametrize("label,argv,opens", MAIN_CASES, ids=[c[0] for c in MAIN_CASES])
def test_main_builds_the_window_inside_the_event_loop(label, argv, opens, paths, tmp_path):
    rec, out = _run_main(tmp_path, "fake", _resolve(argv, paths))
    opens = [[o[0]] + _resolve(o[1:], paths) for o in opens]
    # 본 창은 이벤트 루프가 돈 뒤(loopLevel 1), 시작 화면이 보이는 동안 만든다.
    assert rec[0] == ["init", 1, [True]], rec
    # 경로 열기 → (창 표시, 시작 화면 닫힘) → 선로드 → 업데이트 표시 조회 → 종료 코드 0
    assert rec[1:] == opens + [["warm"], ["probe", True, [False]], ["exit", 0]], rec


def test_main_error_while_building_still_leaves_main(paths, tmp_path):
    """본 창을 만들다 터지면 예전처럼 main() 밖으로 나가고 시작 화면은 닫힌다."""
    rec, out = _run_main(tmp_path, "raise", [])
    assert rec[0] == ["init", 1, [True]], rec
    assert rec[-1] == ["raised", "RuntimeError", "boom-at-start", [False]], rec
    assert not [r for r in rec if r[0] in ("warm", "probe")], rec


def test_selfcheck_has_no_splash_and_no_app(tmp_path):
    """--selfcheck 는 예전 그대로 — 진입점이 QApplication 도 시작 화면도 만들지 않는다."""
    rec, out = _run_main(tmp_path, "selfcheck", ["--selfcheck"])
    assert rec == [["selfcheck", True], ["exit", 0]], rec


def test_main_with_the_real_window(tmp_path):
    """실제 MainWindow 로 한 번: 창이 뜨고, 시작 화면은 닫히고, 정상 종료한다."""
    rec, out = _run_main(tmp_path, "real", [])
    assert rec == [["warm"], ["probe", True, [False], True], ["exit", 0]], rec + [out.stderr]


def test_importing_the_entry_does_not_load_the_main_window():
    """본 창 모듈(약 0.25초)은 시작 화면을 띄운 뒤에 불러온다 — 진입점 import 로 딸려오면 안 된다."""
    env = {**os.environ, "QT_QPA_PLATFORM": "offscreen",
           "PYTHONPATH": os.pathsep.join(p for p in sys.path if p)}
    out = subprocess.run([sys.executable, "-c",
                          "import sys, excel_diff_merge; print('excelmerge.main_window' in sys.modules)"],
                         capture_output=True, text=True, cwd=ROOT, env=env, timeout=120)
    assert out.returncode == 0, out.stdout + out.stderr
    assert out.stdout.strip() == "False"


# ── 4. 순서 고정(소스) ───────────────────────────────────────────────────

def test_the_entry_point_shows_the_splash_before_building_the_window():
    import inspect
    import excel_diff_merge as e
    src = inspect.getsource(e.main)
    assert src.index("_show_splash(app)") < src.index("QTimer.singleShot(0, build_main_window)") \
        < src.index("app.exec_()")
    assert src.index("win.show()") < src.index("splash.finish(win)") \
        < src.index("warm_fallback_readers()") < src.index("win._probe_updates()")
