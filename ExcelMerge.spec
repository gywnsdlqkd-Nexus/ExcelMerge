# -*- mode: python ; coding: utf-8 -*-
import glob
import os
import re
import subprocess
import sys
from PyInstaller.utils.hooks import collect_all

# ── 네이티브(Rust) 모듈 확인 (켤 때만) ──────────────────────────────────────────
# EXCELMERGE_REQUIRE_NATIVE=1 이면 excelmerge/_native<EXT_SUFFIX>(예: .cp314-win_amd64.pyd)가
# 정확히 그 이름 하나만 있고, x64 PE 이며, 허용된 DLL 만 쓰고, 새 프로세스에서 불러와지고,
# build_identity() 가 지금 입력(소스·Cargo.lock·rustc·인터프리터·대상·링크 방식)과 같은
# release 빌드여야 빌드한다. Analysis 뒤에는 그 파일이 정확히 한 번, 기대한 위치에, 같은
# SHA-256 으로 수집됐는지 다시 본다. 아니면 빌드를 멈춘다(오래된·잘못된·시험용 모듈 차단).
# 켜지 않으면 검사하지 않는다 — 네이티브 없이 하는 파이썬 전용 빌드는 지금처럼 된다
# (그때 hiddenimport 'excelmerge._native' 는 경고만 내고 앱은 파이썬 경로로 돈다).
_REQUIRE_NATIVE = os.environ.get("EXCELMERGE_REQUIRE_NATIVE") == "1"
if _REQUIRE_NATIVE:
    import importlib.util as _ilu
    _bn_spec = _ilu.spec_from_file_location(
        "_excelmerge_build_native", os.path.join(SPECPATH, "native", "build_native.py"))  # noqa: F821
    _bn = _ilu.module_from_spec(_bn_spec)
    _bn_spec.loader.exec_module(_bn)
    _nat_ok, _nat_msg, _nat_info = _bn.verify_installed(sys.executable, SPECPATH)  # noqa: F821
    if not _nat_ok:
        raise SystemExit("[빌드 중단] native 모듈 확인 실패 — native/build_native.py 를 먼저 "
                         "실행하세요: " + _nat_msg)
    print("[native] " + _nat_msg)
    subprocess.run([sys.executable, "-X", "utf8", "-I",
                    os.path.join(SPECPATH, "native", "notices.py")], check=True)

# 버전은 excelmerge/__init__.py 의 __version__ 단일 출처에서 읽는다.
# (버전마다 .spec 을 복제하던 관행 제거 — v182~ 이 파일 하나로 빌드)
# SPECPATH 는 PyInstaller 가 주입하는 이 spec 파일이 있는 디렉터리.
with open(os.path.join(SPECPATH, "excelmerge", "__init__.py"), encoding="utf-8") as _f:  # noqa: F821
    _VERSION = re.search(r'__version__\s*=\s*["\']([^"\']+)["\']', _f.read()).group(1)

# python-calamine(Rust 확장)은 컴파일된 _python_calamine 모듈을 포함하므로
# collect_all로 바이너리/서브모듈을 모두 수집해야 프리즈 후에도 동작한다.
_cal_datas, _cal_binaries, _cal_hidden = collect_all('python_calamine')
# orjson(Rust 확장, v178~ 빠른 JSON 파싱)도 컴파일된 확장 모듈이라 동일하게 수집한다.
_orj_datas, _orj_binaries, _orj_hidden = collect_all('orjson')

# ── UCRT(Universal C Runtime) 번들 (v179~ 필수) ────────────────────────────────
# python314.dll은 api-ms-win-crt-*.dll(UCRT)에 의존한다. PyInstaller 6.x는 UCRT가 OS에
# 있다고 가정해 번들에서 제외하는데, UCRT가 없는 사용자 PC에서는
# 'Failed to load Python DLL … 지정된 모듈을 찾을 수 없습니다' 오류가 난다(v178 실사례).
# → Windows SDK의 UCRT 재배포 DLL(ucrtbase.dll + api-ms-win-crt-*.dll)을 번들 루트에 포함.
def _find_ucrt_dir():
    override = os.environ.get("EXCELMERGE_UCRT_DIR")
    if override:
        if not os.path.isabs(override) or not os.path.isdir(override):
            raise SystemExit("[빌드 중단] EXCELMERGE_UCRT_DIR에 SDK의 x64 DLL 폴더 절대 경로를 지정하세요.")
        return override
    base = r"C:\Program Files (x86)\Windows Kits\10\Redist"
    cands = sorted(glob.glob(os.path.join(base, "*", "ucrt", "DLLs", "x64")), reverse=True)
    return cands[0] if cands else None

_ucrt_dir = _find_ucrt_dir()
if not _ucrt_dir:
    raise SystemExit(
        "[빌드 중단] UCRT 재배포 DLL 폴더를 찾지 못했습니다.\n"
        "Windows SDK(UCRT 재배포 구성요소)를 설치하세요 — "
        r"'C:\Program Files (x86)\Windows Kits\10\Redist\<ver>\ucrt\DLLs\x64' 경로가 필요합니다.")
_ucrt_binaries = []
for _file in os.listdir(_ucrt_dir):
    _name = _file.lower()
    if _name == "ucrtbase.dll" or re.fullmatch(r"api-ms-win-(core|crt)-[\w-]+\.dll", _name):
        _ucrt_binaries.append((os.path.join(_ucrt_dir, _file), '.'))
_required = {"ucrtbase.dll"} | {
    f"api-ms-win-crt-{part}-l1-1-0.dll" for part in
    "conio convert environment filesystem heap locale math multibyte private process runtime stdio string time utility".split()
}
_missing = _required - {os.path.basename(f).lower() for f, _ in _ucrt_binaries}
if _missing:
    raise SystemExit("[빌드 중단] UCRT 파일 누락 " + ", ".join(sorted(_missing)))
if os.environ.get("EXCELMERGE_UCRT_DIR"):
    import pefile
    for _dll, _ in _ucrt_binaries:
        with pefile.PE(_dll, fast_load=True) as _pe:
            if _pe.FILE_HEADER.Machine != 0x8664:
                raise SystemExit("[빌드 중단] x64 UCRT DLL이 아닙니다. " + _dll)

a = Analysis(
    ['excel_diff_merge.py'],
    pathex=[],
    binaries=_cal_binaries + _orj_binaries + _ucrt_binaries,
    # 헤더/탭 아이콘(images/)을 번들의 images/ 폴더로 포함(_MEIPASS/images).
    datas=[('native/THIRD_PARTY_NOTICES.txt', '.'),
           ('images/app_icon.ico', 'images'),
           ('images/Key.png', 'images'), ('images/Exception.png', 'images'),
           ('images/Reset.png', 'images'),
           ('images/Excel.png', 'images'), ('images/JSON.png', 'images')]
          + _cal_datas + _orj_datas,
    # 값 전용(v163~) — 수식 평가(formulas/schedula/numpy) 경로 없음.
    # excelmerge._native: 네이티브(Rust) 모듈 — excelmerge/native.py 가 지연 import 하므로 명시한다.
    hiddenimports=['python_calamine', 'python_calamine._python_calamine', 'orjson',
                   'excelmerge._native']
                  + _cal_hidden + _orj_hidden,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    # 번들에 안 들어가야 할 것들 — 프로그램을 켤 때마다 이걸 다 푸느라 느렸다.
    # (실측: 번들 157MB 중 77MB 가 쓰지 않는 것이었고, 빼니 exe 60.9→30.2MB,
    #  켜는 시간 6.4→5.2초. numpy·PIL 을 막고 전체 테스트 820개 통과를 확인했다.)
    #   numpy  — openpyxl 이 '있으면 쓰는' 선택적 의존. 우리 코드는 쓰지 않는다(29MB).
    #   PIL    — openpyxl 의 이미지 지원. 우리는 값만 읽고 XML 만 고친다(12MB).
    #   QtQuick/QtQml 등 — 순수 QtWidgets 앱이라 쓰지 않는다.
    excludes=[
        'numpy', 'PIL', 'pandas', 'scipy', 'matplotlib',
        'PyQt5.QtQuick', 'PyQt5.QtQml', 'PyQt5.Qt3DCore',
        'PyQt5.QtWebEngineWidgets', 'PyQt5.QtMultimedia',
        'tkinter', 'pydoc_data',
    ],
    noarchive=False,
    optimize=0,
)
# 쓰지 않는 Qt 바이너리 — hiddenimport 분석으로는 안 빠지고 바이너리로 딸려온다.
# opengl32sw.dll 하나가 20MB 다. 순수 QtWidgets 앱은 래스터 엔진으로 그리므로
# OpenGL 경로를 타지 않는다. (GPU 드라이버가 부실한 PC 를 만나면 이 줄을 되돌릴 것.)
_DROP_BIN = {n.lower() for n in (
    'opengl32sw.dll',        # 소프트웨어 OpenGL 폴백   20.0 MB
    'd3dcompiler_47.dll',    # Direct3D 셰이더 컴파일러  4.0 MB
    'libGLESv2.dll', 'libEGL.dll',   # ANGLE              3.2 MB
    'Qt5Quick.dll', 'Qt5Qml.dll', 'Qt5QmlModels.dll',   # QML    7.4 MB
    'Qt5Network.dll',        # 업데이트 확인은 urllib 를 쓴다
    'Qt5WebSockets.dll', 'Qt5DBus.dll',
)}
a.binaries = [b for b in a.binaries
              if os.path.basename(b[0]).lower() not in _DROP_BIN]
# 네이티브 필수 빌드면 확인한 바로 그 파일이 번들 목록에 정확히 한 번 들어갔는지 본다.
if _REQUIRE_NATIVE:
    _col_ok, _col_msg = _bn.check_collected(a.binaries, _nat_info["dest"], _nat_info["sha256"])
    if not _col_ok:
        raise SystemExit("[빌드 중단] native 모듈 수집 확인 실패: " + _col_msg)
    print("[native] " + _col_msg)
    # 읽기 포트(읽기 설계 v2 4.3 · 12.6): 번들에 들어간 python-calamine 바인딩의 SHA-256 이
    # excelmerge/native.py 의 READ_PAIRING 표에 있어야 한다. 없으면 frozen 앱의 네이티브 읽기는
    # 실행 중 짝 검사에서 모두 incompatible(파이썬 경로)이 되므로 빌드를 멈춘다.
    _pair_ok, _pair_msg = _bn.check_binding_collected(a.binaries, _bn.read_pairing_table(SPECPATH))  # noqa: F821
    if not _pair_ok:
        raise SystemExit("[빌드 중단] python-calamine 바인딩 짝 확인 실패: " + _pair_msg)
    print("[native] " + _pair_msg)

pyz = PYZ(a.pure)

# ── onefile → onedir (v217~) ────────────────────────────────────────────────
# onefile 은 **켤 때마다** 번들 전체를 %TEMP% 에 푼다. 그게 시작 시간의 가장 큰 몫이었다
# (실측: 같은 코드로 onefile 4.6초 vs onedir 2.7초). 배포는 Inno Setup 설치 파일로 한다
# (installer.iss) — 폴더를 그대로 두면 "압축 안 풀고 exe 만 실행" 사고가 나는데,
# 설치 파일이 그 문제를 없앤다.
#
# exe 이름에 버전을 붙이지 않는다. 설치 경로가 고정돼야 P4V 에 등록한 diff 툴 경로가
# 버전마다 바뀌지 않는다. 버전은 설치 파일 이름(ExcelMerge_Setup_v<N>.exe)에만 붙인다.
exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='ExcelMerge',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    upx_exclude=[],
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=['images/app_icon.ico'],
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,          # UPX 는 PATH 에 없어 어차피 적용되지 않았다(실측: 켜나 끄나 동일)
    upx_exclude=[],
    name='ExcelMerge',  # → dist/ExcelMerge/ExcelMerge.exe
)

if _REQUIRE_NATIVE:
    _ok, _msg = _bn.check_native_directory(
        os.path.join(coll.name, exe.contents_directory), _nat_info["dest"], _nat_info["sha256"])
    if not _ok:
        raise SystemExit("[빌드 중단] " + _msg)
    print("[native] " + _msg)
    _notice = "THIRD_PARTY_NOTICES.txt"
    if _bn.file_sha256(os.path.join(coll.name, exe.contents_directory, _notice)) != \
            _bn.file_sha256(os.path.join(SPECPATH, "native", _notice)):
        raise SystemExit("[빌드 중단] 번들의 네이티브 고지문이 원본과 다릅니다.")
