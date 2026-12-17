# -*- coding: utf-8 -*-
"""릴리스 한 번에 — 게이트 → 버전 bump → CHANGELOG → 커밋 → 빌드 → exe 스모크 → 게시.

RELEASE.md 의 순서를 그대로 따르되, **빠뜨릴 수 없게** 묶은 것이다. 손으로 돌리면
일곱 단계를 매번 같은 순서로 반복해야 하고, 실제로 이런 사고가 났다:

  · 버전을 올린 뒤 테스트를 안 돌려, 새 버전 번호를 하드코딩한 테스트가 깨진 채 빌드됐다.
    → 그래서 이 스크립트는 **bump 다음에** 테스트를 돌린다(옛 순서로는 못 잡는 실패다).
  · CHANGELOG [미배포] 가 비어 있는데 릴리스를 만들어 본문이 빈 적이 있다.
    → 비어 있으면 시작조차 하지 않는다.

사용:
    python release.py 203                 # 전 과정(게시까지)
    python release.py 203 --dry-run       # 무엇을 할지만 보여주고 아무것도 바꾸지 않음
    python release.py 203 --no-publish    # 로컬 커밋·빌드·스모크까지만(푸시/게시 안 함)

중간에 실패하면 그 자리에서 멈춘다. 커밋 이후 단계에서 실패했다면 원인을 고치고 다시
돌리거나, 커밋을 되돌린다(`git reset --hard HEAD~1`) — 푸시·게시는 스모크까지 통과해야
일어나므로, 실패한 빌드가 사용자에게 나가는 일은 없다.
"""
import argparse
import datetime
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile

# 콘솔이 cp949 여도 진행 문구 때문에 죽지 않게 한다. '—'(—)·'▶'·'✖' 는 cp949 로
# 인코딩되지 않아, v206 릴리스가 **버전 bump 직후** UnicodeEncodeError 로 끊긴 적이 있다
# (파일은 이미 고쳐졌는데 커밋 전이라, 손으로 되돌려야 했다). 출력은 부수적인 것이므로
# 인코딩은 그대로 두고 실패한 글자만 대체한다 — 한글은 cp949 에서 그대로 보인다.
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(errors="replace")
    except (AttributeError, OSError):      # 리다이렉트/파이프 등 reconfigure 불가
        pass

HERE = os.path.dirname(os.path.abspath(__file__))
INIT_PY = os.path.join(HERE, "excelmerge", "__init__.py")
CHANGELOG = os.path.join(HERE, "CHANGELOG.md")
UNRELEASED = "## [미배포]"


# ── 순수 함수(테스트 대상) ───────────────────────────────────────────────────

def bump_version(text: str, new_version: str) -> str:
    """__init__.py 본문의 __version__ 을 new_version 으로. 없으면 예외."""
    pat = re.compile(r'^__version__\s*=\s*"(\d+)"', re.M)
    m = pat.search(text)
    if not m:
        raise ValueError("__version__ 을 찾지 못했습니다.")
    if int(new_version) <= int(m.group(1)):
        raise ValueError(f"버전이 뒤로 갑니다: 현재 v{m.group(1)} → v{new_version}")
    return pat.sub(f'__version__ = "{new_version}"', text, count=1)


def current_version(text: str) -> str:
    m = re.search(r'^__version__\s*=\s*"(\d+)"', text, re.M)
    if not m:
        raise ValueError("__version__ 을 찾지 못했습니다.")
    return m.group(1)


def unreleased_body(text: str) -> str:
    """CHANGELOG 의 [미배포] 절 본문(다음 절 직전까지). 없거나 비면 빈 문자열."""
    i = text.find(UNRELEASED)
    if i < 0:
        return ""
    rest = text[i + len(UNRELEASED):]
    m = re.search(r"^## \[", rest, re.M)
    return (rest[:m.start()] if m else rest).strip()


def promote_changelog(text: str, version: str, date: str) -> str:
    """[미배포] 를 [<version>] - <date> 절로 승격하고, 빈 [미배포] 를 새로 얹는다."""
    if UNRELEASED not in text:
        raise ValueError("CHANGELOG 에 [미배포] 절이 없습니다.")
    if not unreleased_body(text):
        raise ValueError("[미배포] 절이 비어 있습니다 — 릴리스 노트가 빈 채로 나갑니다.")
    return text.replace(UNRELEASED, f"{UNRELEASED}\n\n## [{version}] - {date}", 1)


def notes_for(text: str, version: str) -> str:
    """게시용 릴리스 노트 = 해당 버전 절의 본문 그대로."""
    head = f"## [{version}] - "
    i = text.find(head)
    if i < 0:
        raise ValueError(f"CHANGELOG 에 [{version}] 절이 없습니다.")
    rest = text[i:]
    nl = rest.find("\n")
    rest = rest[nl + 1:]
    m = re.search(r"^## \[", rest, re.M)
    return (rest[:m.start()] if m else rest).strip()


def blocking_changes(porcelain: str, allowed: set) -> list:
    """`git status --porcelain` 에서 허용 목록 밖의 변경만 골라 낸다.

    porcelain 한 줄 = 상태 2칸 + 공백 + 경로(' M path', '?? path', 'R  old -> new').
    경로만 떼어 비교한다 — 이름 변경은 도착 경로로 본다.
    """
    out_lines = []
    for line in porcelain.splitlines():
        if not line.strip():
            continue
        path = line[3:].strip().strip('"')
        if " -> " in path:                      # 이름 변경(R) — 새 경로 기준
            path = path.split(" -> ", 1)[1].strip().strip('"')
        if path not in allowed:
            out_lines.append(line)
    return out_lines


# ── 실행 도우미 ──────────────────────────────────────────────────────────────

def run(cmd, **kw):
    print(f"  $ {' '.join(cmd) if isinstance(cmd, list) else cmd}")
    r = subprocess.run(cmd, cwd=HERE, **kw)
    if r.returncode != 0:
        fail(f"명령 실패(exit={r.returncode}): {cmd}")
    return r


def out(cmd) -> str:
    """표준출력 그대로 — **strip 하지 않는다**.

    `git status --porcelain` 은 줄 앞 두 칸이 상태 코드다(' M path' 처럼 앞이 공백일 수
    있다). 통째로 strip 하면 첫 줄의 그 공백이 사라져 경로 파싱이 한 칸 밀린다 —
    실제로 CHANGELOG.md 가 '허용 목록에 있는데도 막힘'으로 잡혔다.
    """
    return subprocess.run(cmd, cwd=HERE, capture_output=True, text=True,
                          encoding="utf-8", errors="replace").stdout


def step(msg):
    print(f"\n▶ {msg}")


def fail(msg):
    print(f"\n✖ {msg}")
    sys.exit(1)


def read(path):
    with open(path, encoding="utf-8", newline="") as f:
        return f.read()


def write(path, text):
    with open(path, "w", encoding="utf-8", newline="") as f:
        f.write(text)


def _alive(pid: int) -> bool:
    """그 PID 가 아직 살아 있나(Windows)."""
    if os.name != "nt":
        return False
    r = subprocess.run(["tasklist", "/FI", f"PID eq {pid}", "/NH"],
                       capture_output=True, text=True, errors="replace")
    return str(pid) in (r.stdout or "")


def _kill_tree(proc, extra_pids=()) -> None:
    """부트로더와 **그 자식(실제 앱)** 까지 함께 종료한다.

    PyInstaller onefile 은 부트로더가 자식 프로세스로 앱을 띄운다. 그래서
    proc.terminate() 는 부모만 죽이고 앱 창은 그대로 남았다 — 배포할 때마다
    'ExcelMerge v<N>' 창이 하나씩 살아남았다(실측: v206 배포 9분 뒤에도 생존).
    자식이 고아가 되기 전에 taskkill /T 로 트리를 먼저 정리하고, 창에서 알아낸
    실제 앱 PID(extra_pids)도 확인 사살한다.
    """
    if os.name == "nt" and proc.poll() is None:
        subprocess.run(["taskkill", "/F", "/T", "/PID", str(proc.pid)],
                       capture_output=True)
    try:
        proc.terminate()
        proc.wait(timeout=10)
    except Exception:
        try:
            proc.kill()
        except Exception:
            pass
    for pid in extra_pids:
        if pid and _alive(pid):
            subprocess.run(["taskkill", "/F", "/T", "/PID", str(pid)],
                           capture_output=True)


def merge_check_dirs():
    """전수 머지 검사에 쓸 A/B 빌드 폴더 — 환경변수로 받는다.

    경로는 머신마다 달라 저장소에 적을 수 없다. sign.py 가 인증서를 환경변수로 받는
    방식과 같다. 둘 중 하나만 설정돼 있으면 설정 실수로 보고 멈춘다.
    """
    a = os.environ.get("EXCELMERGE_CHECK_A", "").strip().strip('"')
    b = os.environ.get("EXCELMERGE_CHECK_B", "").strip().strip('"')
    if not a and not b:
        return None
    if not a or not b:
        fail("EXCELMERGE_CHECK_A 와 EXCELMERGE_CHECK_B 는 **둘 다** 설정해야 합니다.")
    for d in (a, b):
        if not os.path.isdir(d):
            fail(f"EXCELMERGE_CHECK_* 가 가리키는 폴더가 없습니다: {d}")
    return a, b


def merge_check_gate(skip: bool, env):
    """실제 빌드 데이터로 머지를 **전부** 돌려 본다 — 저장 쪽 회귀를 여기서 막는다.

    pytest 로는 부족하다. 합성 조작("셀 하나 고치기", "행 몇 개 지우기")은 실제 머지가
    밟는 경로(열 매칭 · 빈 열/행 삭제 승격 · 행 삽입 · 서식 병합)를 안 밟는다.
    v215 에서 터진 셋도, v222 의 '끝 행 삭제 + 삽입' 도 이 검사에서만 나왔다.

    설정이 없으면 건너뛰되 **그 사실을 반드시 출력한다.** 조용히 넘어가면 '돌렸겠거니'
    가 되고, 실제로 v219~v221 이 그렇게 나갔다. v222 의 버그는 그 셋보다 앞서 있었다.

    원본은 읽기만 한다 — merge_check.py 가 B 를 출력 폴더로 복사해 거기에만 쓴다.
    """
    step("전수 머지 검사 (실제 빌드 데이터)")
    if skip:
        print("  건너뜀 — --skip-merge-check")
        print("    저장 쪽(xlsx_writer/merge_build/staging)을 건드렸다면 반드시 돌릴 것.")
        return
    dirs = merge_check_dirs()
    if dirs is None:
        print("  건너뜀 — EXCELMERGE_CHECK_A / EXCELMERGE_CHECK_B 가 설정돼 있지 않습니다.")
        print("    두 빌드 폴더를 가리키게 두면 릴리스마다 자동으로 돌립니다:")
        print("      set EXCELMERGE_CHECK_A=D:/HyoJun-Park-38_Build/GameData/ExcelData")
        print("      set EXCELMERGE_CHECK_B=D:/HyoJun-Park-40_Build/GameData/ExcelData")
        return
    a, b = dirs
    out_dir = tempfile.mkdtemp(prefix="release_merge_check_")
    print(f"  A {a}")
    print(f"  B {b}")
    try:
        run([sys.executable, "merge_check.py", a, b, out_dir, "--excel"], env=env)
    finally:
        shutil.rmtree(out_dir, ignore_errors=True)


def selfcheck_files():
    """자체 점검에 쓸 A/B **파일** 한 쌍 — 환경변수로 받는다.

    merge_check 는 폴더를 받지만 이건 파일 한 쌍이다. 폴더에서 자동으로 고르지 않는다 —
    크기가 달라도 내용이 같은 쌍이 흔하고(실측: Data_MiniGameRoulette_CS.xlsx 는 크기가
    다른데 변경 셀 0개), 그런 쌍을 집으면 병합·저장 검사가 할 일이 없어진다.
    """
    a = os.environ.get("EXCELMERGE_SELFCHECK_A", "").strip().strip('"')
    b = os.environ.get("EXCELMERGE_SELFCHECK_B", "").strip().strip('"')
    if not a and not b:
        return None
    if not a or not b:
        fail("EXCELMERGE_SELFCHECK_A 와 EXCELMERGE_SELFCHECK_B 는 **둘 다** 설정해야 합니다.")
    for p in (a, b):
        if not os.path.isfile(p):
            fail(f"EXCELMERGE_SELFCHECK_* 가 가리키는 파일이 없습니다: {p}")
    return a, b


SELFCHECK_TIMEOUT = 300   # 초. 실측 4초 — 넉넉히 두되 멈춘 exe 에 릴리스가 매달리지 않게


def selfcheck_gate(version: str, skip: bool, env):
    """빌드된 exe 를 **화면 없이** 몰아 본다 — `ExcelMerge.exe --selfcheck A B 결과.json`.

    exe_smoke 는 창이 뜨는지만 본다. v221(저장 뒤 Ctrl+S 오류 창)은 그걸 통과하고 게시된
    뒤 실기에서야 드러났다. 예전엔 uicheck.py 가 실제 키보드·마우스로 이걸 대신했는데,
    40초 동안 사용자의 입력 장치를 가져갔고, 화면 좌표·색을 짐작하는 방식이라 같은 exe 가
    통과했다 실패했다 했다(v226). 이제 exe 가 스스로 offscreen 으로 돌아 결과를 JSON 으로
    낸다 — 창도 안 뜨고 마우스도 안 쓰므로 그동안 PC 를 그대로 써도 된다.

    설치 없이 dist 의 exe 를 그대로 쓴다 — 그게 나갈 물건이다.
    """
    step("자체 점검 (빌드된 exe 를 화면 없이 몰아 본다)")
    if skip:
        print("  건너뜀 — --skip-selfcheck")
        return
    files = selfcheck_files()
    if files is None:
        print("  건너뜀 — EXCELMERGE_SELFCHECK_A / EXCELMERGE_SELFCHECK_B 가 설정돼 있지 않습니다.")
        print("    변경점이 있는 파일 한 쌍을 가리키게 두면 릴리스마다 자동으로 돌립니다:")
        print("      setx EXCELMERGE_SELFCHECK_A D:/.../36_Build/.../Data_MailBox_CS.xlsx")
        print("      setx EXCELMERGE_SELFCHECK_B D:/.../40_Build/.../Data_MailBox_CS.xlsx")
        return
    a, b = files
    exe = os.path.join(HERE, "dist", "ExcelMerge", "ExcelMerge.exe")
    fd, result_path = tempfile.mkstemp(prefix="excelmerge_selfcheck_", suffix=".json")
    os.close(fd)
    try:
        cmd = [exe, "--selfcheck", a, b, result_path]
        print(f"  $ {' '.join(cmd)}")
        try:
            r = subprocess.run(cmd, cwd=HERE, env=env, timeout=SELFCHECK_TIMEOUT)
        except subprocess.TimeoutExpired:
            fail(f"자체 점검이 {SELFCHECK_TIMEOUT}초 안에 끝나지 않았습니다 — exe 가 멈췄습니다.")
        try:
            with open(result_path, encoding="utf-8") as f:
                res = json.load(f)
        except (OSError, ValueError):
            fail(f"자체 점검 결과를 못 읽었습니다(exit={r.returncode}) — "
                 "exe 가 점검 모드로 뜨지 못했을 수 있습니다(번들에서 QtTest·offscreen 누락 등).")
        for c in res.get("checks", []):
            detail = f" — {c['detail'][:90]}" if c.get("detail") else ""
            print(f"  {'OK  ' if c['ok'] else '실패'} {c['name']}{detail}")
        if str(res.get("version")) != str(version):
            fail(f"점검한 exe 가 v{res.get('version')} 입니다 — v{version} 빌드가 아닙니다.")
        if r.returncode != 0 or not res.get("ok"):
            fail("자체 점검 실패 — 게시하지 않습니다.")
        print(f"  통과 ({res.get('seconds')}초, 창·마우스 사용 없음)")
    finally:
        try:
            os.remove(result_path)
        except OSError:
            pass


def iscc_path() -> str:
    """Inno Setup 컴파일러(ISCC.exe) 경로. 못 찾으면 멈춘다.

    설치 파일 없이 릴리스하면 올릴 자산이 없다 — 조용히 넘어가면 안 된다.
    winget 으로 깔면 사용자 폴더에 들어간다(관리자 설치가 아님).
    """
    import glob
    cands = [
        os.path.join(os.environ.get("LOCALAPPDATA", ""),
                     "Programs", "Inno Setup 6", "ISCC.exe"),
        r"C:\Program Files (x86)\Inno Setup 6\ISCC.exe",
        r"C:\Program Files\Inno Setup 6\ISCC.exe",
    ]
    cands += glob.glob(r"C:\Program Files*\Inno Setup *\ISCC.exe")
    for c in cands:
        if c and os.path.isfile(c):
            return c
    fail("Inno Setup(ISCC.exe)을 찾지 못했습니다 — "
         "winget install --id JRSoftware.InnoSetup 로 설치하세요.")


def exe_smoke(version: str, timeout: int = 90) -> None:
    """빌드된 exe 를 띄워 '창이 뜨고 살아 있는지' 확인하고 닫는다(Windows 전용).

    파일이 만들어졌다는 것만으로는 부족하다 — 과거에 부트로더/DLL 문제로 '빌드는 됐는데
    실행이 안 되는' 사고가 있었다(RELEASE.md 참고).

    끝나면 **띄운 것을 전부 거둔다** — _kill_tree 주석 참조.
    """
    exe = os.path.join(HERE, "dist", "ExcelMerge", "ExcelMerge.exe")
    if not os.path.isfile(exe):
        fail(f"빌드 결과가 없습니다: {exe}")
    if os.name != "nt":
        print("  (Windows 아님 — 실행 스모크 건너뜀)")
        return
    import ctypes
    import time
    proc = subprocess.Popen([exe], cwd=HERE)
    found_pid = 0          # finally 가 참조한다 — try 안에서 처음 만들면 안 된다
    try:
        user32 = ctypes.windll.user32
        want = f"ExcelMerge v{version}"
        found = None
        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline and found is None:
            time.sleep(1.0)
            if proc.poll() is not None:
                fail(f"exe 가 조기 종료했습니다(exit={proc.returncode}).")

            def cb(hwnd, _lp):
                nonlocal found, found_pid
                buf = ctypes.create_unicode_buffer(256)
                user32.GetWindowTextW(hwnd, buf, 256)
                if buf.value.strip() == want and user32.IsWindowVisible(hwnd):
                    found = hwnd
                    owner = ctypes.c_uint(0)
                    user32.GetWindowThreadProcessId(hwnd, ctypes.byref(owner))
                    found_pid = owner.value          # 창을 가진 = 진짜 앱 프로세스
                return True

            proto = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
            user32.EnumWindows(proto(cb), 0)
        if found is None:
            fail(f"'{want}' 창이 {timeout}초 안에 뜨지 않았습니다.")
        print(f"  창 확인: {want}")
    finally:
        _kill_tree(proc, (found_pid,))
        leftover = [p for p in (proc.pid, found_pid) if p and _alive(p)]
        if leftover:
            # 릴리스를 막을 일은 아니다(빌드는 멀쩡하다) — 다만 조용히 넘기지 않는다.
            print(f"  ⚠ 스모크 프로세스가 남았습니다: {leftover} — 수동으로 종료하세요.")


# ── 본체 ─────────────────────────────────────────────────────────────────────

def main():
    ap = argparse.ArgumentParser(description="ExcelMerge 릴리스 한 번에")
    ap.add_argument("version", help="새 버전(정수). 예: 203")
    ap.add_argument("--dry-run", action="store_true",
                    help="검사만 하고 아무것도 바꾸지 않는다")
    ap.add_argument("--no-publish", action="store_true",
                    help="로컬 커밋·빌드·스모크까지만 — 푸시/게시는 하지 않는다")
    ap.add_argument("--skip-merge-check", action="store_true",
                    help="전수 머지 검사를 건너뛴다(저장 쪽을 안 건드렸을 때만)")
    ap.add_argument("--skip-selfcheck", action="store_true",
                    help="빌드된 exe 의 자체 점검을 건너뛴다")
    args = ap.parse_args()

    if not args.version.isdigit():
        fail("버전은 정수여야 합니다(예: 203).")

    step("사전 점검")
    init_text = read(INIT_PY)
    cur = current_version(init_text)
    print(f"  현재 v{cur} → 새 v{args.version}")
    bump_version(init_text, args.version)          # 역행이면 여기서 멈춘다

    chg = read(CHANGELOG)
    body = unreleased_body(chg)
    if not body:
        fail("CHANGELOG [미배포] 절이 비어 있습니다 — 변경점을 먼저 적으세요.")
    print(f"  [미배포] 항목 {len(body.splitlines())}줄 확인")

    allowed = {"excelmerge/__init__.py", "CHANGELOG.md"}
    blocking = blocking_changes(out(["git", "status", "--porcelain"]), allowed)
    if blocking:
        fail("커밋되지 않은 변경이 있습니다(먼저 커밋하세요):\n    "
             + "\n    ".join(blocking))
    print("  작업 트리 깨끗")

    if args.dry_run:
        date = datetime.date.today().isoformat()
        print("\n[dry-run] 다음을 수행합니다:")
        print("  0) Rust 확장 release 빌드 (GNU, locked, offline)")
        print(f"  1) __version__ = \"{args.version}\"")
        print(f"  2) CHANGELOG: [미배포] → [{args.version}] - {date}")
        print("  3) pytest (버전 올린 뒤에 돌린다)")
        _d = merge_check_dirs()
        print("  3b) 전수 머지 검사: "
              + ("건너뜀(--skip-merge-check)" if args.skip_merge_check
                 else (f"{_d[0]} <-> {_d[1]}" if _d
                       else "건너뜀(EXCELMERGE_CHECK_A/B 미설정)")))
        print("  4) 커밋: chore(release): v{0} — 버전 bump + CHANGELOG".format(args.version))
        print("  5) PyInstaller 빌드 (네이티브 필수) + 서명 시도")
        print("  6) exe 실행 스모크(창 확인)")
        _u = selfcheck_files()
        print("  6b) 자체 점검(화면 없이): "
              + ("건너뜀(--skip-selfcheck)" if args.skip_selfcheck
                 else (f"{os.path.basename(_u[0])} <-> {os.path.basename(_u[1])}" if _u
                       else "건너뜀(EXCELMERGE_SELFCHECK_A/B 미설정)")))
        if not args.no_publish:
            print("  7) 푸시 + GitHub Release 게시(노트는 CHANGELOG 절 그대로)")
        print("\n릴리스 노트 미리보기 —")
        print("\n".join("    " + l for l in body.splitlines()[:12]))
        return

    step("Rust 확장 빌드")
    env = dict(os.environ, PYTHONIOENCODING="utf-8")
    build_env = dict(env, RUSTUP_TOOLCHAIN="stable-x86_64-pc-windows-gnu",
                     CARGO_NET_OFFLINE="true", EXCELMERGE_REQUIRE_NATIVE="1")
    run([sys.executable, "-X", "utf8", "-I", "native/build_native.py"], env=build_env)

    step("버전 bump + CHANGELOG 승격")
    date = datetime.date.today().isoformat()
    write(INIT_PY, bump_version(init_text, args.version))
    write(CHANGELOG, promote_changelog(chg, args.version, date))
    print(f"  v{args.version} / {date}")

    step("테스트 게이트 (버전 올린 뒤 — 버전에 묶인 테스트까지 잡는다)")
    run([sys.executable, "-m", "pytest", "tests/", "-q"], env=env)
    run([sys.executable, "tests/smoke_test.py"], env=env)

    merge_check_gate(args.skip_merge_check, env)

    step("커밋")
    run(["git", "add", "excelmerge/__init__.py", "CHANGELOG.md"])
    run(["git", "commit", "-m",
         f"chore(release): v{args.version} — 버전 bump + CHANGELOG"])

    step("빌드")
    # --noconfirm 이 없으면 dist/ExcelMerge 가 남아 있을 때 PyInstaller 가 지울지
    # 물어본다. 릴리스는 파이프 뒤에서 돌아 그 물음에 답할 수 없고 그대로 실패한다 —
    # onedir 로 바꾼 뒤 dist 를 비우지 않은 **두 번째 릴리스부터** 매번 걸린다.
    run([sys.executable, "-X", "utf8", "-m", "PyInstaller", "--noconfirm", "ExcelMerge.spec"],
        env=build_env)
    # 앱 exe 를 먼저 서명한 뒤 설치 파일로 묶는다 — 순서가 바뀌면 설치 파일 안의 exe 가
    # 미서명 상태로 들어간다.
    run([sys.executable, "sign.py",
         os.path.join("dist", "ExcelMerge", "ExcelMerge.exe")], env=env)

    step("설치 파일 만들기")
    run([iscc_path(), f"/DMyVersion={args.version}", "installer.iss"], env=env)
    run([sys.executable, "sign.py",
         os.path.join("dist", "ExcelMerge_Setup.exe")], env=env)

    step("exe 실행 스모크")
    exe_smoke(args.version)

    selfcheck_gate(args.version, args.skip_selfcheck, env)

    if args.no_publish:
        print(f"\n✔ v{args.version} 로컬 준비 완료 — 푸시/게시는 하지 않았습니다.")
        print("   게시하려면: python release.py {0} 을 --no-publish 없이 다시 "
              "돌리거나,\n   git push 후 python make_release.py --publish --notes ..."
              .format(args.version))
        return

    step("푸시")
    run(["git", "push", "origin", "HEAD:main"])

    step("게시")
    notes = notes_for(read(CHANGELOG), args.version)
    run([sys.executable, "make_release.py", "--publish", "--notes", notes], env=env)

    print(f"\n✔ v{args.version} 배포 완료")


if __name__ == "__main__":
    main()
