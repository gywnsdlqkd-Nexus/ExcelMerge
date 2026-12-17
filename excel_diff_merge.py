"""ExcelMerge 진입점 — 실제 구현은 excelmerge 패키지에 있다."""
import os
import sys

from PyQt5.QtCore import QSize, QTimer
from PyQt5.QtWidgets import QApplication, QSplashScreen

# 자체 점검(--selfcheck)은 사용자의 설정·로그를 건드리면 안 된다. 진단 로그 경로는
# excelmerge 를 import 하는 **순간** 정해지므로 격리는 그 import 보다 앞에서 한다.
from excelmerge import selfcheck as _selfcheck
if _selfcheck.requested():
    _selfcheck.isolate_environment()

from excelmerge.theme import load_app_icon


def _parse_args(argv=None) -> tuple[str, str, str, str]:
    """
    P4V diff 호출 형식: -s <원본> -d <수정본>
    P4V merge 호출 형식: -b <기준> -s <theirs> -d <yours> -r <결과>  (P4V: -b %b -s %1 -d %2 -r %r)
    위치 인자 2개: <파일A> <파일B>   /   3개: <왼쪽> <가운데(기준)> <오른쪽>  (WinMerge 순서)
    반환: (path_a, path_b, base, result) — 없으면 빈 문자열.
      base 가 있으면 3파일 비교: 왼쪽 = path_a, 가운데 = base, 오른쪽 = path_b.
    """
    args = list(sys.argv[1:] if argv is None else argv)
    path_a = path_b = base = result = ""
    i = 0
    positional = []
    while i < len(args):
        if args[i] == "-s" and i + 1 < len(args):
            path_a = args[i + 1]; i += 2
        elif args[i] == "-d" and i + 1 < len(args):
            path_b = args[i + 1]; i += 2
        elif args[i] == "-b" and i + 1 < len(args):
            base = args[i + 1]; i += 2
        elif args[i] == "-r" and i + 1 < len(args):
            result = args[i + 1]; i += 2
        elif not args[i].startswith("-"):
            positional.append(args[i]); i += 1
        else:
            i += 1
    if len(positional) >= 3 and not (path_a or path_b or base):
        # WinMerge 순서 — 왼쪽, 가운데(기준), 오른쪽
        path_a, base, path_b = positional[:3]
        return path_a, path_b, base, result
    # -s/-d 없이 위치 인자로 넘어온 경우
    if not path_a and len(positional) >= 1:
        path_a = positional[0]
    if not path_b and len(positional) >= 2:
        path_b = positional[1]
    return path_a, path_b, base, result


def _set_windows_app_user_model_id():
    """Windows 작업 표시줄이 앱을 python.exe 그룹과 분리하고
    우리가 지정한 아이콘을 사용하도록 AppUserModelID를 등록한다."""
    if sys.platform != "win32":
        return
    try:
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(
            "ExcelMerge.App")
    except Exception:
        pass


def _apply_command_line(win, argv=None):
    """P4V 등 외부 도구가 커맨드라인으로 넘긴 경로를 맞는 탭으로 연다.

    폴더가 하나라도 있으면 폴더 비교 탭, 아니면 파일 비교 탭으로 연다.
    기준(-b 또는 위치 인자 3개)이 있으면 3파일 비교 탭으로 연다.
    """
    path_a, path_b, base, result = _parse_args(argv)
    a_is_dir = bool(path_a) and os.path.isdir(path_a)
    b_is_dir = bool(path_b) and os.path.isdir(path_b)
    a_is_file = bool(path_a) and os.path.isfile(path_a)
    b_is_file = bool(path_b) and os.path.isfile(path_b)
    if base:
        # 3파일 비교 — 경로가 틀려도 화면이 무엇이 없는지 알려 준다(조용히 2파일로 바꾸지 않는다).
        win.open_merge3(path_a, base, path_b, result)
    elif a_is_dir or b_is_dir:
        win.open_folder_compare(path_a if a_is_dir else "",
                                path_b if b_is_dir else "")
    elif a_is_file or b_is_file:
        win.open_file_compare(path_a if a_is_file else "",
                              path_b if b_is_file else "")


# 본 창 클래스는 시작 화면을 띄운 **뒤에** 불러온다. 불러오기만 약 0.25초라 시작 화면이
# 그만큼 늦게 뜬다. 시험은 이 이름을 바꿔 끼워 진입점을 검사한다.
MainWindow = None


def _main_window_class():
    global MainWindow
    if MainWindow is None:
        from excelmerge.main_window import MainWindow as _cls
        MainWindow = _cls
    return MainWindow


# 시작 화면 그림 크기(앱 아이콘 ICO 에 들어 있는 가장 큰 크기).
_SPLASH_SIZE = 256


def _show_splash(app):
    """그림만 있는 시작 화면을 바로 띄운다. 띄우지 못하면 None.

    본 창(MainWindow)은 실제 Windows 화면에서 만드는 데 3초 넘게 걸린다. 그중 약
    2.5초는 처음 글꼴을 쓸 때와 처음 버튼 크기를 잴 때 Windows·Qt 쪽에서 기다리는
    시간이라 코드로 줄이지 못했다. 그래서 그동안 보일 화면을 먼저 띄운다.
    **글자를 넣지 않는다** — 글꼴을 쓰는 순간 그 1초 대기에 걸려 시작 화면도 늦게 뜬다.
    """
    try:
        pix = app.windowIcon().pixmap(QSize(_SPLASH_SIZE, _SPLASH_SIZE))
        if pix.isNull():
            return None
        splash = QSplashScreen(pix)
        splash.show()
        app.processEvents()   # 본 창을 만드는 동안은 화면을 못 그리므로 지금 그린다
        return splash
    except Exception:
        return None


def main():
    # 릴리스 게이트의 자체 점검 — 화면 없이 돌고 결과를 JSON 으로 남긴 뒤 끝난다.
    if _selfcheck.requested():
        sys.exit(_selfcheck.main())
    # 크래시/미처리 예외를 %APPDATA%/ExcelMerge/crash.log 에 기록(재현 어려운 버그 진단용).
    try:
        from excelmerge.crashlog import install as _install_crashlog
        _install_crashlog()
    except Exception:
        pass
    _set_windows_app_user_model_id()
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    app.setWindowIcon(load_app_icon())

    # 시작 화면을 먼저 띄우고, 본 창은 이벤트 루프가 돈 다음에 만든다.
    splash = _show_splash(app)
    state = {}

    def build_main_window():
        try:
            win = _main_window_class()()
            state["win"] = win          # 창 객체가 사라지지 않게 붙잡아 둔다

            # P4V 등 외부 도구가 커맨드라인으로 경로를 넘긴 경우 자동 로드.
            _apply_command_line(win)

            win.show()
            if splash is not None:
                splash.finish(win)

            # 창이 뜬 **뒤에** 폴백용 무거운 모듈을 백그라운드로 올린다. 시작 경로에 두면
            # 1초 넘게 느려지고, 아예 안 올리면 .xls 를 처음 열 때 GUI 가 0.9초 멈춘다.
            try:
                from excelmerge.loaders import warm_fallback_readers
                warm_fallback_readers()
            except Exception:
                pass

            # 시작할 때는 **버튼 표시만** 정하는 조용한 조회를 한다 — 받을 게 있으면 버튼을
            # 강조하고, 없으면 흐리게 둔다. 창을 띄우거나 설치하는 일은 절대 없다(강제
            # 업데이트가 불편하다는 피드백으로 v198 에서 없앤 정책 그대로). 받을지 말지는
            # 여전히 사용자가 그 버튼을 눌러 정한다.
            win._probe_updates()
        except BaseException as exc:   # 예전처럼 main() 밖으로 내보내 크래시 로그에 남긴다
            state["error"] = exc
            if splash is not None:
                splash.close()
            app.exit(1)

    QTimer.singleShot(0, build_main_window)
    code = app.exec_()
    if "error" in state:
        raise state["error"]
    sys.exit(code)


if __name__ == "__main__":
    main()
