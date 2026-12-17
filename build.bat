@echo off
setlocal
cd /d "%~dp0" || exit /b 1
set "PY=%~dp0.venv\Scripts\python.exe"
set "RUSTUP_TOOLCHAIN=stable-x86_64-pc-windows-gnu"
set "CARGO_NET_OFFLINE=true"
set "EXCELMERGE_REQUIRE_NATIVE=1"
"%PY%" -X utf8 -I native\build_native.py
if not "%ERRORLEVEL%"=="0" goto result
REM 버전 무관 단일 빌드 스크립트 — 버전은 ExcelMerge.spec 이 excelmerge/__init__.py 에서 읽는다.
REM --noconfirm: dist/ExcelMerge 가 남아 있어도 묻지 않고 덮어쓴다(onedir).
"%PY%" -X utf8 -m PyInstaller --noconfirm ExcelMerge.spec
:result
set BUILD_RC=%ERRORLEVEL%
echo BUILD_EXIT_CODE=%BUILD_RC%
if not "%BUILD_RC%"=="0" (
    pause
    exit /b %BUILD_RC%
)
REM 코드 서명(인증서가 환경변수로 설정돼 있으면 서명, 없으면 건너뜀 — 빌드는 막지 않음).
"%PY%" sign.py dist\ExcelMerge\ExcelMerge.exe
REM 설치 파일은 release.py 가 만든다(ISCC + installer.iss). 여기서는 앱 폴더까지만.
