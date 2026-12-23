# -*- coding: utf-8 -*-
"""pytest 공통 설정 — 경로/Qt 오프스크린/QApplication 싱글턴을 한 곳에서 세팅.

기존 테스트 파일은 각자 `sys.path.insert`·`QT_QPA_PLATFORM=offscreen`·
`QApplication.instance() or QApplication([])` 를 반복했다. pytest 실행 시엔
이 conftest 가 그 역할을 대신하며, 개별 파일을 `python tests/xxx.py` 로 직접 실행하는
모드도 그대로 동작하도록 기존 부트스트랩은 남겨 두었다(중복이나 무해).
"""
import os
import sys

# Qt 는 import 시점에 플랫폼 플러그인을 고르므로 PyQt5 import 전에 설정해야 한다.
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _ROOT not in sys.path:
    sys.path.insert(0, _ROOT)

import pytest


def pytest_configure(config):
    """Qt 슬롯에서 조용히 사라지는 예외를 모아 둔다 — 아래 픽스처가 실패로 바꾼다.

    C++ 가 부른 슬롯(closeEvent·타이머·시그널) 안에서 예외가 처리되지 않으면,
    PyQt5 는 sys.excepthook 을 부르고 **그대로 지나간다.** 트레이스백은 pytest 가
    가로챈 출력에 담겼다가 테스트가 통과하면 버려지고, 그 테스트는 **초록색으로
    끝난다.** 즉 앱 안에서 실제로 터진 예외가 테스트에서는 아무 표시도 남기지 않는다.

    실제로 v220 의 회귀(저장이 끝난 워커 참조로 isRunning() 호출)가 이 구멍으로
    빠져나가 실기에서야 오류 창으로 드러났다.

    여기서는 모으기만 하고, 판정은 no_unhandled_qt_exceptions 가 한다 — 어느
    테스트가 터뜨렸는지 짚어 줘야 쓸모가 있기 때문이다.
    """
    import traceback

    config._qt_slot_errors = []
    prev = sys.excepthook

    def _hook(exc_type, exc, tb):
        config._qt_slot_errors.append(
            "".join(traceback.format_exception(exc_type, exc, tb)))
        prev(exc_type, exc, tb)

    sys.excepthook = _hook
    config.add_cleanup(lambda: setattr(sys, "excepthook", prev))


@pytest.fixture(autouse=True)
def no_unhandled_qt_exceptions(request):
    """그 테스트가 도는 동안 Qt 슬롯에서 예외가 샜으면 **실패시킨다.**

    자기 구간에 새로 쌓인 것만 본다 — 앞 테스트가 흘린 것까지 뒤집어쓰면 범인이
    엉뚱해진다.
    """
    errs = getattr(request.config, "_qt_slot_errors", None)
    if errs is None:
        yield
        return
    start = len(errs)
    yield
    new = errs[start:]
    if new:
        pytest.fail("Qt 슬롯에서 처리되지 않은 예외 "
                    f"{len(new)}건 — 앱에서는 조용히 지나간다:\n\n"
                    + "\n".join(new))


@pytest.fixture(scope="session")
def qapp():
    """세션 1회 QApplication. Qt 위젯/모델을 다루는 테스트에서 인자로 받아 쓴다."""
    from PyQt5.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    yield app

@pytest.fixture(autouse=True)
def isolated_appdata(tmp_path, monkeypatch):
    """모든 테스트에 **자기 APPDATA** 를 준다 — 전역 자동 적용.

    앱은 키 위치·검사 제외 열·로그를 %APPDATA%/ExcelMerge 에 쓴다. 격리하지 않으면
    테스트가 실제 사용자 설정을 덮어쓴다.

    예전엔 각 테스트 파일이 알아서 막았는데, 다섯 파일은 **모듈 수준에서**
    `os.environ["APPDATA"] = tempfile.mkdtemp(...)` 를 했다. 그게 두 가지 문제를 만들었다.

      · **되돌아오지 않는다.** 한 번 바뀌면 그 뒤로 수집되는 모든 테스트가 그 값을
        쓴다. 이 집은 PyQt5 가 사용자 site-packages(%APPDATA% 아래)에 깔려 있어서,
        자식 프로세스를 띄우는 테스트가 PyQt5 를 못 찾고 깨졌다 — 코드는 멀쩡한데
        **수집 순서에 따라** 결과가 달라졌다.
      · **치우지 않는다.** mkdtemp 로 만들기만 하고 지우지 않아 임시 폴더가 쌓였다
        (실측: 1549개, 357MB).

    tmp_path 는 테스트마다 새로 나오고 pytest 가 오래된 것을 알아서 지운다.
    monkeypatch 는 테스트가 끝나면 환경변수를 되돌린다. 둘 다 해결된다.

    개별 파일이 자기 APPDATA 를 또 지정해도 문제없다 — 나중 것이 이긴다.
    """
    d = tmp_path / "appdata"
    d.mkdir(exist_ok=True)
    monkeypatch.setenv("APPDATA", str(d))
    return d



@pytest.fixture(autouse=True)
def fixed_code_page(monkeypatch):
    """인코딩 추정이 시험 PC 의 코드 페이지에 따라 달라지지 않게 한국어(CP949)로 정해 둔다."""
    from excelmerge import loaders
    monkeypatch.setattr(loaders, "_ansi_code_page", lambda: ("cp949", "CP949"))


@pytest.fixture(autouse=True)
def discard_answer(monkeypatch):
    """'저장하지 않은 병합 준비를 버릴까요?' 확인 창(excelmerge.confirm.ask_discard)의 답 — 기본 '예'.

    화면 없는 시험에서 모달 질문은 답할 사람이 없어 멈춘다. 이 확인이 생기기 전의 동작(묻지 않고
    버림)과 같은 답을 기본으로 준다 — 닫기·F5·키 변경을 거치는 예전 시험들의 기대가 그대로다.
    묻는 동작 자체를 보는 시험은 `discard_answer.answer = False` 로 바꾸고 `.calls` 로 물음을 본다.
    """
    from excelmerge import confirm

    class _Answer:
        answer = True
        calls: list = []

    ans = _Answer()
    ans.calls = []

    def _ask(parent, text, title="병합 준비 버리기"):
        ans.calls.append((title, text))
        return ans.answer

    monkeypatch.setattr(confirm, "ask_discard", _ask)
    return ans


@pytest.fixture
def no_leftover_windows(qapp):
    """앞 시험이 닫지 않은 메인 창을 숨긴다 — 업데이트 설치는 같은 프로세스에 보이는 메인 창마다 묻는다."""
    from PyQt5.QtWidgets import QApplication
    from excelmerge.main_window import MainWindow
    for w in QApplication.topLevelWidgets():
        if isinstance(w, MainWindow):
            w.hide()
