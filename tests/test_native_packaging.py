"""도구를 실행하지 않고 Windows 배포 진입점과 고지문 연결을 검사한다."""
from pathlib import Path
import re
import sys

import pytest

import release


ROOT = Path(__file__).resolve().parents[1]


@pytest.mark.parametrize("stop", ["dry", "native", "freeze"])
def test_release_native_required(monkeypatch, stop):
    # 파일·Git·빌드 호출을 모두 대역으로 바꾸고 늦어도 패키징 직전에 멈춘다.
    files = {release.INIT_PY: '__version__ = "1"', release.CHANGELOG: "## [미배포]\n내용"}
    monkeypatch.setattr(release, "read", files.__getitem__)
    monkeypatch.setattr(release, "write", files.__setitem__)
    monkeypatch.setattr(release, "out", lambda cmd: "")
    monkeypatch.setattr(release, "merge_check_gate", lambda *args: None)
    monkeypatch.setattr(release, "merge_check_dirs", lambda: None)
    monkeypatch.setattr(release, "selfcheck_files", lambda: None)
    monkeypatch.setattr(sys, "argv", ["release.py", "2"] + (["--dry-run"] if stop == "dry" else []))
    monkeypatch.setenv("EXCELMERGE_REQUIRE_NATIVE", "0")
    calls = []

    def fake_run(cmd, env=None):
        calls.append(cmd)
        if "native/build_native.py" in cmd or "PyInstaller" in cmd:
            assert cmd[0] == sys.executable
            assert env["EXCELMERGE_REQUIRE_NATIVE"] == "1"
            assert env["CARGO_NET_OFFLINE"] == "true"
            assert env["RUSTUP_TOOLCHAIN"] == "stable-x86_64-pc-windows-gnu"
            if stop == "native" or "PyInstaller" in cmd:
                raise SystemExit(1)
        assert "sign.py" not in cmd

    monkeypatch.setattr(release, "run", fake_run)
    if stop == "dry":
        release.main()
        assert not calls
    else:
        with pytest.raises(SystemExit):
            release.main()
        assert "native/build_native.py" in calls[0]
        assert "--test-hooks" not in calls[0] and "--debug" not in calls[0]
        if stop == "freeze":
            assert "PyInstaller" in calls[-1]
        else:
            assert len(calls) == 1
    if stop != "freeze":
        assert release.current_version(files[release.INIT_PY]) == "1"


def test_batch_requires_native_before_freezing_and_signing():
    bat = (ROOT / "build.bat").read_text(encoding="utf-8")
    native = bat.index(r"native\build_native.py")
    freeze = bat.index("-m PyInstaller")
    assert bat.index('set "EXCELMERGE_REQUIRE_NATIVE=1"') < native < freeze
    assert 'if not "%ERRORLEVEL%"=="0" goto result' in bat[native:freeze]
    assert freeze < bat.index(":result") < bat.index("exit /b %BUILD_RC%") < bat.index("sign.py")


def test_native_notices_include_license_bodies():
    text = (ROOT / "native/THIRD_PARTY_NOTICES.txt").read_text(encoding="utf-8")
    listing, bodies = text.split("===== [", 1)
    assert "encoding_rs " in listing and "LICENSE-WHATWG" in listing
    assert "LICENSE-UNICODE" in listing and "LLVM Exceptions" in bodies
    assert "Permission is hereby granted" in bodies
    refs = set(re.findall(r"^    \[(\d+)\]", listing, re.M))
    assert refs and refs == set(re.findall(r"^===== \[(\d+)\] =====", text, re.M))
    assert "native/THIRD_PARTY_NOTICES.txt" in (ROOT / "ExcelMerge.spec").read_text(encoding="utf-8")
