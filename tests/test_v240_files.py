# -*- coding: utf-8 -*-
"""파일을 안전하게 바꾼다 — 저장 · 폴더 병합 · 업데이트(v240).

  M-I7        저장해도 대상의 권한 · 숨김 속성 · 대체 스트림 · 만든 날짜가 남는다.
  M-I1        폴더 병합 복사가 도중에 실패해도 대상은 원래 내용 그대로다. 임시 파일은 남지 않는다.
  M-I2 · O-07 비교한 뒤(질문 창이 떠 있거나 쓰는 동안 포함) 외부에서 바뀐 파일은 덮어쓰지 않는다.
  O-01        업데이트 설치도 창 닫기와 같이 묻고, 저장이 끝난 뒤 창 닫기 경로로 끝난다.
모두 합성 데이터다.
"""
import ctypes
import os
import re
import stat
import subprocess
import threading
import time

import openpyxl
import pytest
from PyQt5.QtCore import QObject, pyqtSignal
from PyQt5.QtWidgets import QApplication, QDialog, QMessageBox

from excelmerge import workers, xlsx_writer
from excelmerge.constants import DIR_A2B
from excelmerge.loaders import clear_values_cache, load_values_any
from excelmerge.workers import copy_pairs

windows = pytest.mark.skipif(os.name != "nt", reason="Windows 파일 속성")


def _book(path, sheets):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, rows in sheets.items():
        ws = wb.create_sheet(name)
        for r in rows:
            ws.append(r)
    wb.save(str(path))
    return str(path)


def _values(path, sheet=None):
    clear_values_cache()
    return load_values_any(str(path), None, sheet)


def _wait(pred, timeout=20.0):
    app = QApplication.instance()
    end = time.time() + timeout
    while time.time() < end:
        app.processEvents()
        if pred():
            return True
        time.sleep(0.01)
    return bool(pred())


def _names(folder):
    return sorted(os.listdir(folder))


def _icacls(*args):
    return subprocess.run(["icacls", *map(str, args)], capture_output=True, check=True,
                          creationflags=0x08000000).stdout


def _skip_if_deletable(box):
    """권한으로 막은 폴더에서도 파일을 지울 수 있는 계정(CI 의 관리자)이면 시험의 전제가 서지 않는다."""
    p = box / "probe.txt"
    p.write_bytes(b"")
    try:
        os.remove(p)
    except PermissionError:
        _icacls(p, "/grant", "*S-1-1-0:F")
        os.remove(p)
        return
    pytest.skip("이 계정은 권한으로 막은 폴더의 파일도 지울 수 있다")


def _explicit_acl(path):
    """물려받지 않고 직접 준 권한 항목."""
    return sorted(x for x in re.findall(rb"[^\s:]+:\(\S+", _icacls(path)) if b"(I)" not in x)


def _set_hidden(path):
    assert ctypes.windll.kernel32.SetFileAttributesW(str(path), 2)


def _dress(path):
    """권한 항목 · 숨김 · 대체 스트림 · 옛 만든 날짜를 붙인다 → 확인 함수."""
    _icacls(path, "/grant", "*S-1-5-32-545:(RX,WD)")
    with open(str(path) + ":origin", "w") as f:
        f.write("warehouse")
    time.sleep(0.05)
    _set_hidden(path)
    acl, born = _explicit_acl(path), os.stat(path).st_birthtime_ns
    assert acl

    def check():
        assert _explicit_acl(path) == acl, "직접 준 권한이 사라졌다"
        assert os.stat(path).st_file_attributes & 2, "숨김 속성이 풀렸다"
        assert open(str(path) + ":origin").read() == "warehouse"
        assert os.stat(path).st_birthtime_ns == born, "만든 날짜가 바뀌었다"
    return check


# ── 1) 파일 바꾸기 ────────────────────────────────────────────────────────────

@windows
def test_saving_a_cell_keeps_permissions_and_attributes(tmp_path, links):
    p = _book(tmp_path / "Inventaire.xlsx", {"Stock": [["Réf", "Qté"], ["A-1", 4]]})
    check, before = _dress(p), os.stat(p).st_mtime_ns
    xlsx_writer._write_patches_to_file(p, {"B2": "9"}, sheet_name="Stock")
    assert _values(p) == [["Réf", "Qté"], ["A-1", "9"]]
    check()
    assert os.stat(p).st_mtime_ns > before, "수정 시각이 그대로면 바뀐 줄 모른다"
    assert _names(tmp_path) == ["Inventaire.xlsx", "appdata"]


def _fake_replace(code, times, *, moved=False, gone=False):
    """ReplaceFileW 가 code 로 times 번 실패한 뒤 진짜로 돈다. moved = 옛 파일은 이미 옮겨짐, gone = 옛 파일이 없어짐."""
    from excelmerge import file_replace
    real, left = file_replace._replace_file_w, [times]

    def fake(dst, src, backup):
        if left[0] <= 0:
            return real(dst, src, backup)
        left[0] -= 1
        if moved:
            os.rename(dst, backup)
        if gone:
            os.remove(dst)
        return code
    return fake


@pytest.fixture(params=["links", "no-links"])
def links(request, monkeypatch):
    """하드 링크를 쓸 수 있는 위치와 없는 위치(FAT · 일부 파일 서버)."""
    from excelmerge import file_replace
    if request.param == "no-links":
        def unsupported(*_a, **_k):
            raise OSError(1, "Incorrect function")
        monkeypatch.setattr(file_replace.os, "link", unsupported)
    return request.param


@windows
def test_target_never_disappears_while_it_is_replaced(tmp_path):
    """바꾸는 순간에 다른 프로그램이 열어도 파일이 있어야 한다 — ReplaceFileW 만 쓰면 잠깐 없어진다."""
    from excelmerge import file_replace
    dst = tmp_path / "orders.xlsx"
    dst.write_bytes(b"old")
    look = ctypes.WinDLL("kernel32").GetFileAttributesW
    look.argtypes, look.restype = [ctypes.c_wchar_p], ctypes.c_uint32
    seen, stop = [0, 0], threading.Event()

    def watch():
        while not stop.is_set():
            seen[look(str(dst)) == 0xFFFFFFFF] += 1
    t = threading.Thread(target=watch)
    t.start()
    try:
        for i in range(100):
            src = tmp_path / "new.tmp"
            src.write_bytes(b"%d" % i)
            file_replace.replace_file(str(src), str(dst), expect={str(dst): file_replace.file_stat(str(dst))})
    finally:
        stop.set()
        t.join()
    assert seen[0] > 100 and not seen[1], seen
    assert dst.read_bytes() == b"99" and _names(tmp_path) == ["appdata", "orders.xlsx"]


@windows
def test_file_opened_at_the_last_moment_is_waited_for(tmp_path, monkeypatch):
    """권한을 옮긴 뒤 바꾸기 직전에 누가 연 경우 — 새 내용을 잃지 않고 기다렸다 바꾼다."""
    from excelmerge import file_replace
    src, dst = tmp_path / "new.tmp", tmp_path / "orders.xlsx"
    src.write_bytes(b"new")
    dst.write_bytes(b"old")
    check, real, held = _dress(dst), file_replace._replace_file_w, []

    def then_open(*a):
        err = real(*a)
        if not held:
            held.append(open(dst, "rb"))
            threading.Timer(0.3, held[0].close).start()
        return err
    monkeypatch.setattr(file_replace, "_replace_file_w", then_open)
    file_replace.replace_file(str(src), str(dst), expect={str(dst): file_replace.file_stat(str(dst))})
    assert held and dst.read_bytes() == b"new"
    check()
    assert _names(tmp_path) == ["appdata", "orders.xlsx"]


def _hold(path, share, access=0x80000000):
    """다른 프로그램처럼 연다 → 닫는 함수. share: 1 읽기 · 2 쓰기 · 4 삭제 허용."""
    k = ctypes.WinDLL("kernel32", use_last_error=True)
    k.CreateFileW.argtypes = [ctypes.c_wchar_p] + [ctypes.c_uint32] * 2 + [ctypes.c_void_p] + [ctypes.c_uint32] * 2 + [ctypes.c_void_p]
    k.CreateFileW.restype, k.CloseHandle.argtypes = ctypes.c_void_p, [ctypes.c_void_p]
    h = k.CreateFileW(str(path), access, share, None, 3, 0, None)
    assert h != ctypes.c_void_p(-1).value, ctypes.get_last_error()
    return lambda: k.CloseHandle(h)


@windows
@pytest.mark.parametrize("posix", [True, False], ids=["posix-rename", "old-server"])
def test_a_reader_that_allows_deletion_does_not_block_saving(tmp_path, monkeypatch, posix):
    """백신이나 다른 비교 창처럼 삭제를 허용하고 읽는 프로그램이 계속 열고 있어도 저장된다."""
    from excelmerge import file_replace
    src, dst = tmp_path / "new.tmp", tmp_path / "orders.xlsx"
    src.write_bytes(b"new")
    dst.write_bytes(b"old")
    check, info = _dress(dst), file_replace._set_info
    if not posix:
        monkeypatch.setattr(file_replace, "_set_info", lambda p, kind, data: 87 if kind == 22 else info(p, kind, data))
    close = _hold(dst, 7)
    try:
        started = time.monotonic()
        file_replace.replace_file(str(src), str(dst), timeout=20, expect={str(dst): file_replace.file_stat(str(dst))})
        assert time.monotonic() - started < 15, "닫히길 기다렸다"
    finally:
        close()
    assert dst.read_bytes() == b"new"
    check()
    assert _names(tmp_path) == ["appdata", "orders.xlsx"]


@windows
def test_a_program_that_is_still_writing_is_waited_for(tmp_path, links):
    """삭제를 허용하고 이어 쓰는 프로그램(셸 리다이렉션 등) — 바꿔 버리면 그 뒤에 쓰는 내용이 사라진다."""
    from excelmerge import file_replace
    src, dst = tmp_path / "new.tmp", tmp_path / "log.csv"
    src.write_bytes(b"new")
    dst.write_bytes(b"old")
    close = _hold(dst, 7, 0x40000000)
    try:
        with pytest.raises(PermissionError) as e:
            file_replace.replace_file(str(src), str(dst), timeout=0.2)
        assert e.value.winerror == 32
    finally:
        close()
    assert dst.read_bytes() == b"old" and src.read_bytes() == b"new"
    assert _names(tmp_path) == ["appdata", "log.csv", "new.tmp"]


@windows
def test_server_that_refuses_for_a_moment_is_tried_again(tmp_path, monkeypatch):
    """파일 서버에서 누가 잠깐 조회해 거절된 것으로는 대상이 잠깐 없어지는 방법을 쓰지 않는다."""
    from excelmerge import file_replace
    src, dst = tmp_path / "new.tmp", tmp_path / "orders.xlsx"
    src.write_bytes(b"new")
    dst.write_bytes(b"old")
    real, refusals = file_replace._rename_over, [5, 5]
    monkeypatch.setattr(file_replace, "_rename_over", lambda a, b: refusals.pop() if refusals else real(a, b))
    monkeypatch.setattr(file_replace, "_swap_keeping", lambda *_a: pytest.fail("대상이 잠깐 없어지는 방법을 썼다"))
    monkeypatch.setattr(file_replace, "_DENIED_WAIT", 60)
    file_replace.replace_file(str(src), str(dst), timeout=60)
    assert dst.read_bytes() == b"new" and not refusals


@windows
@pytest.mark.parametrize("held", [0.3, None])
def test_new_file_opened_by_a_scanner(tmp_path, monkeypatch, held):
    """권한을 옮긴 새 파일을 백신 등이 잡으면 기다린다. 계속 잡고 있으면 대상의 이름으로 알리고 대상은 그대로다."""
    from excelmerge import file_replace
    src, dst = tmp_path / "a.csv", tmp_path / "orders.csv"
    src.write_bytes(b"new")
    dst.write_bytes(b"old")
    real, close = file_replace._replace_file_w, []

    def then_scan(target, new, backup):
        err = real(target, new, backup)
        if not close:
            close.append(_hold(target, 3))
            if held:
                threading.Timer(held, close[0]).start()
        return err
    monkeypatch.setattr(file_replace, "_replace_file_w", then_scan)
    if held:
        file_replace.copy_over(str(src), str(dst))
        assert dst.read_bytes() == b"new" and _names(tmp_path) == ["a.csv", "appdata", "orders.csv"]
        return
    monkeypatch.setattr(file_replace.replace_file, "__defaults__", (0.2,))
    try:
        with pytest.raises(PermissionError) as e:
            file_replace.copy_over(str(src), str(dst))
        assert e.value.winerror == 32 and e.value.filename == str(dst)
        assert dst.read_bytes() == b"old"
    finally:
        close[0]()


@windows
@pytest.mark.parametrize("late", [False, True])
def test_target_that_becomes_read_only_leaves_no_temporary_files(tmp_path, monkeypatch, late):
    """저장하는 동안 형상 관리 도구 등이 대상을 읽기 전용으로 바꾼 경우 — 하드 링크도 읽기 전용이라 그냥은 안 지워진다."""
    from excelmerge import file_replace
    src, dst = tmp_path / "new.tmp", tmp_path / "orders.xlsx"
    src.write_bytes(b"new")
    dst.write_bytes(b"old")
    link = os.link

    def then_lock(a, b):
        link(a, b)
        os.chmod(dst, stat.S_IREAD)
    if late:
        monkeypatch.setattr(file_replace.os, "link", then_lock)
    else:
        os.chmod(dst, stat.S_IREAD)
    try:
        with pytest.raises(PermissionError):
            file_replace.replace_file(str(src), str(dst), timeout=0.3)
        assert dst.read_bytes() == b"old" and not os.access(dst, os.W_OK), "읽기 전용이 풀렸다"
        assert _names(tmp_path) == ["appdata", "new.tmp", "orders.xlsx"]
    finally:
        os.chmod(dst, stat.S_IREAD | stat.S_IWRITE)


@windows
@pytest.mark.parametrize("stuck", [False, True])
def test_change_saved_during_the_replacement_itself_is_not_lost(tmp_path, monkeypatch, stuck):
    """마지막 확인을 지난 뒤 대상을 연 프로그램이 저장한 경우 — 되돌리고, 못 되돌리면 어디 있는지 알린다."""
    from excelmerge import file_replace
    src, dst = tmp_path / "new.tmp", tmp_path / "plan.xlsx"
    src.write_bytes(b"ours")
    dst.write_bytes(b"old")
    rename, replace = file_replace._rename_over, os.replace

    def over(a, b):
        with open(b, "r+b") as f:
            f.write(b"theirs")
        return rename(a, b)

    def back(a, b):
        if stuck:
            raise PermissionError(13, "denied", a, 5, b)
        return replace(a, b)
    monkeypatch.setattr(file_replace, "_rename_over", over)
    monkeypatch.setattr(file_replace.os, "replace", back)
    monkeypatch.setattr(file_replace._bring_back, "__defaults__", (0.1,))
    with pytest.raises(file_replace.OriginalMovedError if stuck else file_replace.FileChangedError) as e:
        file_replace.replace_file(str(src), str(dst), expect={str(dst): file_replace.file_stat(str(dst))})
    if stuck:
        assert open(str(e.value).splitlines()[-1], "rb").read() == b"theirs"
    else:
        assert dst.read_bytes() == b"theirs" and _names(tmp_path) == ["appdata", "plan.xlsx"]


@windows
@pytest.mark.parametrize("times", [2, 10_000])
@pytest.mark.parametrize("code,state", [(1175, {}), (1176, {}), (1176, {"gone": True}), (1177, {"moved": True}),
                                        (32, {}), (5, {}), (50, {}), (1, {})])
def test_target_is_never_missing_after_a_failed_replace(tmp_path, monkeypatch, links, code, state, times):
    from excelmerge import file_replace
    src, dst = tmp_path / "new.tmp", tmp_path / "orders.xlsx"
    src.write_bytes(b"complete new")
    dst.write_bytes(b"old")
    monkeypatch.setattr(file_replace, "_replace_file_w", _fake_replace(code, times, **state))
    file_replace.replace_file(str(src), str(dst), timeout=0.3)
    assert dst.read_bytes() == b"complete new"
    assert _names(tmp_path) == ["appdata", "orders.xlsx"]


@windows
@pytest.mark.parametrize("code,state", [(1175, {}), (1176, {}), (1177, {"moved": True}), (5, {}), (32, {})])
def test_old_contents_stay_when_nothing_can_replace_the_file(tmp_path, monkeypatch, links, code, state):
    from excelmerge import file_replace
    src, dst = tmp_path / "new.tmp", tmp_path / "orders.xlsx"
    src.write_bytes(b"complete new")
    dst.write_bytes(b"old")
    before = file_replace.file_stat(str(dst))
    monkeypatch.setattr(file_replace, "_replace_file_w", _fake_replace(code, 10_000, **state))

    def denied(a, b):
        raise PermissionError(13, "denied", a, 5, b)
    monkeypatch.setattr(file_replace.os, "replace", denied)
    with pytest.raises(PermissionError):
        file_replace.replace_file(str(src), str(dst), timeout=0.2, expect={str(dst): before})
    assert dst.read_bytes() == b"old" and src.read_bytes() == b"complete new"
    assert _names(tmp_path) == ["appdata", "new.tmp", "orders.xlsx"]


@windows
def test_moved_original_that_is_locked_still_leaves_a_target(tmp_path, monkeypatch):
    """옛 파일을 옮긴 뒤 멈췄고(1177) 두 파일 모두 이름을 바꿀 수 없으면 옛 내용을 복사해 되살린다."""
    from excelmerge import file_replace
    src, dst, old = tmp_path / "new.tmp", tmp_path / "orders.xlsx", tmp_path / "old.tmp"
    src.write_bytes(b"new")
    old.write_bytes(b"old")
    f, g = open(src, "rb"), open(old, "rb")
    try:
        assert file_replace._put_back(str(old), str(src), str(dst), timeout=0.1) is False
    finally:
        f.close()
        g.close()
    assert dst.read_bytes() == b"old"


@windows
def test_a_reader_that_stays_open_is_reported_as_in_use(tmp_path, links):
    src, dst = tmp_path / "new.tmp", tmp_path / "orders.xlsx"
    src.write_bytes(b"new")
    dst.write_bytes(b"old")
    with open(dst, "rb"), pytest.raises(PermissionError) as e:
        xlsx_writer.replace_file(str(src), str(dst), timeout=0.2)
    assert e.value.winerror == 32, "'액세스 거부' 로는 파일이 열려 있는 것을 알 수 없다"
    assert dst.read_bytes() == b"old"


def test_change_made_while_waiting_for_the_file_is_not_overwritten(tmp_path, links):
    """바꾸려고 기다리던 파일을 연 프로그램이 그 사이에 저장하고 닫는 경우."""
    from excelmerge.file_replace import FileChangedError, file_stat, replace_file
    src, dst = tmp_path / "new.tmp", tmp_path / "plan.xlsx"
    src.write_bytes(b"ours")
    dst.write_bytes(b"old")
    seen = file_stat(str(dst))
    f = open(dst, "r+b")

    def finish():
        f.write(b"theirs")
        f.close()
    threading.Timer(0.3, finish).start()
    if os.name != "nt":
        time.sleep(0.5)
    with pytest.raises(FileChangedError) as e:
        replace_file(str(src), str(dst), expect={str(dst): seen})
    assert e.value.path == str(dst) and dst.read_bytes() == b"theirs"


@windows
def test_change_made_between_the_check_and_the_replacement_is_brought_back(tmp_path, monkeypatch, links):
    from excelmerge import file_replace
    src, dst = tmp_path / "new.tmp", tmp_path / "plan.xlsx"
    src.write_bytes(b"ours")
    dst.write_bytes(b"old")
    check, real = _dress(dst), file_replace._replace_file_w

    def late(target, *a):
        with open(target, "r+b") as f:
            f.write(b"theirs")
        return real(target, *a)
    monkeypatch.setattr(file_replace, "_replace_file_w", late)
    with pytest.raises(file_replace.FileChangedError):
        file_replace.replace_file(str(src), str(dst), expect={str(dst): file_replace.file_stat(str(dst))})
    assert dst.read_bytes() == b"theirs"
    check()
    assert [n for n in _names(tmp_path) if n != "new.tmp"] == ["appdata", "plan.xlsx"]


def test_file_that_appeared_after_the_comparison_is_not_overwritten(tmp_path):
    from excelmerge.file_replace import FileChangedError, replace_file
    src, dst = tmp_path / "new.tmp", tmp_path / "result.xlsx"
    src.write_bytes(b"ours")
    assert replace_file(str(src), str(dst), expect={str(dst): None})
    src.write_bytes(b"again")
    with pytest.raises(FileChangedError):
        replace_file(str(src), str(dst), expect={str(dst): None})
    assert dst.read_bytes() == b"ours"


@windows
@pytest.mark.parametrize("code", [1175, 1176, 1177])
def test_location_that_always_refuses_replacefile_does_not_wait_long(tmp_path, monkeypatch, links, code):
    """ReplaceFileW 를 늘 거절하는 파일 서버에서 파일마다 3초씩 기다리면 폴더 병합이 몇 분씩 걸린다."""
    from excelmerge import file_replace
    src, dst = tmp_path / "new.tmp", tmp_path / "orders.xlsx"
    src.write_bytes(b"new")
    dst.write_bytes(b"old")
    monkeypatch.setattr(file_replace, "_replace_file_w", _fake_replace(code, 10_000, moved=code == 1177))
    waits = []
    monkeypatch.setattr(file_replace.time, "sleep", waits.append)     # 걸린 시간은 PC 사정에 따라 달라 쉰 시간만 센다
    file_replace.replace_file(str(src), str(dst))
    assert sum(waits) < 1.5
    assert dst.read_bytes() == b"new" and _names(tmp_path) == ["appdata", "orders.xlsx"]


# ── 2) 폴더 병합 ──────────────────────────────────────────────────────────────

@windows
def test_failed_copy_leaves_the_target_as_it_was(tmp_path):
    """원본의 뒷부분을 읽지 못하면 예전엔 대상이 잘린 채 남았다."""
    import msvcrt
    a, b = tmp_path / "A", tmp_path / "B"
    a.mkdir(), b.mkdir()
    src, dst = a / "catalog.csv", b / "catalog.csv"
    src.write_bytes(os.urandom(3_500_000))
    old = b"id,name\n1,lamp\n" * 100_000
    dst.write_bytes(old)
    with open(src, "r+b") as f:
        f.seek(3_300_000)
        msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1000)
        done, fails, merged = copy_pairs([(str(src), str(dst), "catalog.csv")])
        f.seek(3_300_000)
        msvcrt.locking(f.fileno(), msvcrt.LK_UNLCK, 1000)
    assert (done, merged, len(fails)) == (0, [], 1)
    assert dst.read_bytes() == old, "대상이 깨졌다"
    assert _names(b) == ["catalog.csv"]


@windows
def test_folder_merge_keeps_the_target_attributes(tmp_path, links):
    a, b = tmp_path / "A", tmp_path / "B"
    a.mkdir(), b.mkdir()
    src = _book(a / "給与.xlsx", {"表": [["社員", "額"], ["佐藤", 30]]})
    dst = _book(b / "給与.xlsx", {"表": [["社員", "額"], ["佐藤", 10]]})
    check = _dress(dst)
    os.chmod(src, stat.S_IREAD)
    try:
        assert copy_pairs([(src, dst, "給与.xlsx")]) == (1, [], ["給与.xlsx"])
    finally:
        os.chmod(src, stat.S_IREAD | stat.S_IWRITE)
    assert open(src, "rb").read() == open(dst, "rb").read()
    check()
    assert os.access(dst, os.W_OK) and _names(b) == ["給与.xlsx"]


@pytest.mark.parametrize("error", [OSError("disk full"), KeyboardInterrupt()])
def test_no_temporary_file_remains_after_an_error(tmp_path, monkeypatch, error):
    from excelmerge import file_replace
    src, dst = tmp_path / "a.json", tmp_path / "b.json"
    src.write_text("[1]")
    dst.write_text("[0]")

    def fail(*_a, **_k):
        raise error
    monkeypatch.setattr(file_replace, "replace_file", fail)
    if isinstance(error, OSError):
        done, fails, _ = copy_pairs([(str(src), str(dst), "b.json")])
        assert done == 0 and fails == ["b.json: disk full"]
    else:
        with pytest.raises(KeyboardInterrupt):
            copy_pairs([(str(src), str(dst), "b.json")])
    assert dst.read_text() == "[0]" and _names(tmp_path) == ["a.json", "appdata", "b.json"]


def test_temporary_copy_is_not_listed_in_the_folder_comparison(tmp_path, monkeypatch):
    from excelmerge import file_replace
    from excelmerge.folder_compare import scan_folder
    src, dst = tmp_path / "A" / "t.csv", tmp_path / "B" / "t.csv"
    src.parent.mkdir(), dst.parent.mkdir()
    src.write_text("a,1")
    dst.write_text("a,2")
    seen, real = [], file_replace.replace_file

    def spy(tmp, target, **kw):
        assert open(tmp).read() == "a,1" and dst.read_text() == "a,2", "다 복사하기 전에 대상을 건드렸다"
        seen.append((len(_names(dst.parent)), list(scan_folder(str(dst.parent)))))
        return real(tmp, target, **kw)
    monkeypatch.setattr(file_replace, "replace_file", spy)
    assert copy_pairs([(str(src), str(dst), "t.csv")])[0] == 1
    assert seen == [(2, ["t.csv"])]


def test_source_that_changes_during_the_copy_is_a_failure(tmp_path, monkeypatch):
    from excelmerge import file_replace
    src, dst = tmp_path / "a.csv", tmp_path / "b.csv"
    src.write_text("x" * 100)
    dst.write_text("old")
    real, n = file_replace.file_stat, []

    def moving(path):
        st = real(path)
        if path == str(src):
            n.append(1)
            return (st[0] + len(n), st[1])
        return st
    monkeypatch.setattr(file_replace, "file_stat", moving)
    done, fails, _ = copy_pairs([(str(src), str(dst), "b.csv")])
    assert done == 0 and "원본 파일이 변경" in fails[0]
    assert dst.read_text() == "old" and _names(tmp_path) == ["a.csv", "appdata", "b.csv"]


@windows
@pytest.mark.parametrize("fail", [False, True])
def test_new_file_in_a_folder_where_nothing_can_be_renamed_or_deleted(tmp_path, monkeypatch, fail):
    """새 파일을 만들 수만 있는 폴더(제출함)에는 임시 파일을 두지 않는다 — 이름도 못 바꾸고 지우지도 못한다."""
    from excelmerge import file_replace
    src, box = tmp_path / "Réponse.csv", tmp_path / "dépôt"
    box.mkdir()
    src.write_bytes(b"new" * 1000)
    _icacls(box, "/inheritance:r", "/grant", "*S-1-1-0:(RX,WD,AD,WEA,WA,RC,S,WDAC)",
            "/grant", "*S-1-1-0:(OI)(IO)(RX,W)")
    _skip_if_deletable(box)
    if fail:
        monkeypatch.setattr(file_replace, "_digest", lambda _p: b"")
        monkeypatch.setattr(file_replace, "_remove", lambda _p: None)      # 지울 수 없다 — 기다리지 않는다
    try:
        done, fails, _ = copy_pairs([(str(src), str(box / "r.csv"), "r.csv")])
        assert _names(box) == ["r.csv"], "임시 파일이 남았다"
    finally:
        _icacls(box, "/reset")
        _icacls(box, "/grant", "*S-1-1-0:(OI)(CI)F")
        for p in box.iterdir():
            _icacls(p, "/reset")
    assert (done, len(fails)) == ((0, 1) if fail else (1, 0))
    if not fail:
        assert (box / "r.csv").read_bytes() == src.read_bytes()


def test_new_file_whose_temporary_name_is_too_long_is_still_copied(tmp_path, monkeypatch):
    """경로 길이 제한에 가까우면 임시 이름이 대상 이름보다 길어 만들 수 없다."""
    from excelmerge import file_replace
    src, dst = tmp_path / "s.csv", tmp_path / "a.csv"
    src.write_text("x,1")
    monkeypatch.setattr(file_replace, "_side_path", lambda p: str(tmp_path / ("n" * 300)))
    monkeypatch.setattr(file_replace.sys, "platform", "win32")
    monkeypatch.setattr(file_replace, "_open_to_delete", lambda p, probe=False: 206)
    assert copy_pairs([(str(src), str(dst), "a.csv")]) == (1, [], ["a.csv"])
    assert dst.read_text() == "x,1" and _names(tmp_path) == ["a.csv", "appdata", "s.csv"]


@windows
@pytest.mark.parametrize("deny_folder,deny_file", [("(WD)", None), ("(DC)", "(DE)")])
@pytest.mark.parametrize("fail", [False, True])
def test_writable_file_in_a_folder_that_cannot_swap_files(tmp_path, monkeypatch, deny_folder, deny_file, fail):
    """폴더에 새 파일을 만들 권한이나 파일을 지울 권한이 없어도, 쓸 수 있는 파일은 예전처럼 병합된다.
    도중에 실패하면 옛 내용을 되돌린다."""
    from excelmerge import file_replace
    src, box = tmp_path / "a.csv", tmp_path / "shared"
    box.mkdir()
    dst = box / "a.csv"
    src.write_bytes(b"new" * 1000)
    dst.write_bytes(b"old" * 400)
    if deny_file:
        _icacls(dst, "/deny", f"*S-1-1-0:{deny_file}")
    _icacls(box, "/deny", f"*S-1-1-0:{deny_folder}")
    real, calls = file_replace._write_over, []

    def broken(a, b):
        calls.append(b)
        if len(calls) == 1:
            with open(b, "r+b") as f:
                f.write(b"half")
                f.truncate(10)
            raise OSError("network lost")
        real(a, b)
    if fail:
        monkeypatch.setattr(file_replace, "_write_over", broken)
    try:
        started = time.monotonic()
        done, fails, _ = copy_pairs([(str(src), str(dst), "a.csv")])
        assert time.monotonic() - started < 2, "권한이 없는 것은 기다려도 풀리지 않는다"
        assert _names(box) == ["a.csv"]
    finally:
        _icacls(box, "/remove:d", "*S-1-1-0")
        _icacls(dst, "/remove:d", "*S-1-1-0")
    if fail:
        assert done == 0 and "network lost" in fails[0]
        assert dst.read_bytes() == b"old" * 400
    else:
        assert (done, fails) == (1, [])
        assert dst.read_bytes() == b"new" * 1000


# ── 3) 저장하는 동안의 외부 변경 ──────────────────────────────────────────────

class _Dialogs(list):
    """떠야 할 창을 띄우지 않고 (종류, 제목, 본문)으로 모은다. on_question 은 질문 창이 떠 있는 동안 할 일."""
    on_question = None


@pytest.fixture
def dialogs(monkeypatch):
    seen = _Dialogs()
    for kind in ("information", "warning", "critical"):
        monkeypatch.setattr(QMessageBox, kind,
                            staticmethod(lambda *a, _k=kind, **k: seen.append((_k, a[1], a[2]))))

    def question(*a, **k):
        seen.append(("question", a[1], a[2]))
        if seen.on_question:
            seen.on_question()
        return QMessageBox.Yes
    monkeypatch.setattr(QMessageBox, "question", staticmethod(question))
    return seen


@pytest.fixture
def win(qapp, no_leftover_windows, dialogs, discard_answer):
    from excelmerge.main_window import MainWindow
    w = MainWindow()
    w.show()
    yield w
    discard_answer.answer = True
    w.close()
    w.deleteLater()
    qapp.processEvents()


ORDERS_A = {"Orders": [["Order", "City", "Total"], ["S-1", "Lyon", 10], ["S-2", "Oslo", 20]],
            "Staff": [["Code", "Name"], ["k1", "Ann"], ["k2", "Bo"]]}
ORDERS_B = {"Orders": [["Order", "City", "Total"], ["S-1", "Lyon", 11], ["S-2", "Oslo", 22]],
            "Staff": [["Code", "Name"], ["k1", "Anna"], ["k2", "Bob"]]}


def _compared(view):
    return bool(view._diff_matrix) and view.status.currentMessage().startswith("비교 완료")


def _open_pair(win, tmp_path):
    a, b = _book(tmp_path / "a.xlsx", ORDERS_A), _book(tmp_path / "b.xlsx", ORDERS_B)
    view = win.open_file_compare(a, b)
    assert _wait(lambda: _compared(view))
    return view, a, b


def _stage_both_sheets(view, row=1):
    view._staged[(row, 2)] = DIR_A2B
    view.sheet_tabs.setCurrentIndex(1)
    assert _wait(lambda: view._current_sheet == "Staff" and _compared(view))
    view._staged[(row, 1)] = DIR_A2B


def _outside(path, sheet="Orders", row=("S-9", "Rome", 99)):
    """다른 프로그램이 파일에 행을 더해 저장했다."""
    wb = openpyxl.load_workbook(path)
    wb[sheet].append(row)
    wb.save(path)
    return _values(path, sheet)


def _touch_before_replace(monkeypatch, action):
    """저장 검증이 끝나고 파일을 바꾸기 직전에 한 번 끼어든다."""
    real, done = xlsx_writer._verify_saved, []

    def verify(*a, **k):
        real(*a, **k)
        if not done:
            done.append(action())
    monkeypatch.setattr(xlsx_writer, "_verify_saved", verify)
    return done


def _stopped(dialogs, path):
    return [d for d in dialogs if d[0] == "warning" and d[1] == "저장 중단"
            and "외부에서 변경되어 저장을 중단" in d[2] and d[2].endswith(path)]


@pytest.mark.parametrize("sheets", [1, 2])
def test_two_file_save_stops_when_the_target_changes_while_saving(win, tmp_path, dialogs, monkeypatch, sheets):
    view, _a, b = _open_pair(win, tmp_path)
    if sheets == 2:
        _stage_both_sheets(view)
    else:
        view._staged[(1, 2)] = DIR_A2B
    pending = view.pending_cells()
    outside = _touch_before_replace(monkeypatch, lambda: _outside(b))
    view._save_staged("b")
    assert _wait(lambda: not view._save_in_flight and dialogs)
    assert _values(b, "Orders") == outside[0], "외부에서 저장한 행을 덮어썼다"
    assert _stopped(dialogs, b), dialogs
    assert "저장할 파일이 외부에서" in dialogs[-1][2]
    assert not [d for d in dialogs if d[0] == "critical"]
    assert view.pending_cells() == pending == sheets, "병합 준비가 사라졌다"
    assert view.panels["b"].save_btn.isEnabled()
    assert "새로고침" in view.status.currentMessage()
    assert _names(tmp_path) == ["a.xlsx", "appdata", "b.xlsx"]

    # 새로고침한 뒤 다시 병합하면 저장된다
    view._run_refresh()
    assert _wait(lambda: _compared(view))
    col = 2 if view._current_sheet == "Orders" else 1
    view._staged[(1, col)] = DIR_A2B
    view._save_staged("b")
    assert _wait(lambda: not view._save_in_flight and _compared(view))
    assert _values(b, view._current_sheet)[1] == _values(tmp_path / "a.xlsx", view._current_sheet)[1]
    assert _values(b, "Orders")[-1] == ["S-9", "Rome", "99"]


def test_two_file_save_stops_when_the_source_changes_while_saving(win, tmp_path, dialogs, monkeypatch):
    view, a, b = _open_pair(win, tmp_path)
    view._staged[(1, 2)] = DIR_A2B
    before = _values(b, "Orders")
    _touch_before_replace(monkeypatch, lambda: _outside(a))
    view._save_staged("b")
    assert _wait(lambda: not view._save_in_flight and dialogs)
    assert _values(b, "Orders") == before and view._staged
    assert _stopped(dialogs, a) and "원본 값을 가져올 파일" in dialogs[-1][2]


@pytest.mark.parametrize("views", ["two", "three"])
def test_where_the_original_was_kept_is_shown(win, tmp_path, dialogs, monkeypatch, views):
    """원래 파일을 다른 이름으로 남긴 채 멈추면 그 위치를 알린다 — '외부에서 변경' 으로 가리면 파일을 잃어버린다."""
    from excelmerge import diff3_workers, file_replace
    if views == "two":
        view, _a, target = _open_pair(win, tmp_path)
        view._staged[(1, 2)] = DIR_A2B
    else:
        view, target = _open3(win, tmp_path, "")
        view._auto_merge()
    # 가짜 replace 는 읽는 중인 파일을 기다리지 않는다 — 뒤에서 하는 확인이 끝난 뒤에 저장한다
    assert _wait(lambda: view._notes is not None and view._sheet_check != "busy" and view._sheet_notes_worker is None)
    kept = target + ".kept"

    def replace(_src, dst, **_k):
        os.rename(dst, kept)
        raise file_replace.OriginalMovedError("원래 파일은 다음 위치에 보관되어 있습니다.\n" + kept)
    monkeypatch.setattr(xlsx_writer, "replace_file", replace)
    monkeypatch.setattr(diff3_workers, "replace_file", replace)
    if views == "two":
        view._save_staged("b")
    else:
        view._save()
    assert _wait(lambda: not view._save_in_flight and dialogs)
    assert [d for d in dialogs if kept in d[2]], dialogs


def test_error_caused_by_an_outside_change_is_reported_as_such(win, tmp_path, dialogs, monkeypatch):
    """쓰는 동안 파일이 바뀌어 읽다가 실패하면 알 수 없는 오류 대신 외부 변경으로 알린다."""
    view, _a, b = _open_pair(win, tmp_path)
    view._staged[(1, 2)] = DIR_A2B

    def write(*_a, **_k):
        _outside(b)
        raise OSError("Bad CRC-32")
    monkeypatch.setattr(workers, "_write_patches_to_file", write)
    view._save_staged("b")
    assert _wait(lambda: not view._save_in_flight and dialogs)
    assert _stopped(dialogs, b) and not [d for d in dialogs if d[0] == "critical"]


def test_consecutive_multi_sheet_saves_are_not_taken_for_outside_changes(win, tmp_path, dialogs):
    view, a, b = _open_pair(win, tmp_path)
    for row in (1, 2):
        view.sheet_tabs.setCurrentIndex(0)
        assert _wait(lambda: view._current_sheet == "Orders" and _compared(view)
                     and view._post_save_carry is None)
        _stage_both_sheets(view, row)
        view._save_staged("b")
        assert _wait(lambda: not view._save_in_flight and view._post_save_carry is None and _compared(view))
    assert not [d for d in dialogs if d[0] != "information"], dialogs
    for sheet in ORDERS_A:
        assert _values(b, sheet) == _values(a, sheet)


def test_worker_writing_both_files_does_not_block_itself(tmp_path, qapp):
    """한 워커가 두 파일을 차례로 써도 앞에 쓴 파일을 외부 변경으로 보지 않는다."""
    from excelmerge.constants import DIR_B2A
    from excelmerge.diff_engine import compute_diff
    from excelmerge.file_replace import file_stat
    a, b = _book(tmp_path / "a.xlsx", ORDERS_A), _book(tmp_path / "b.xlsx", ORDERS_B)
    m, meta = compute_diff(_values(a, "Orders"), _values(b, "Orders"), 0, 0)
    w = workers.StagedMergeWorker(a, b, m, meta, {(1, 2): DIR_A2B, (2, 2): DIR_B2A}, "Orders",
                                  expect={p: file_stat(p) for p in (a, b)})
    errors = []
    w.error.connect(errors.append)
    w.run()
    assert not errors
    assert [r[2] for r in _values(a, "Orders")] == [r[2] for r in _values(b, "Orders")] == ["Total", "10", "22"]


def _open3(win, tmp_path, result):
    head = ["Key", "Text", "Note"]
    left = _book(tmp_path / "left.xlsx", {"Texte": [head, ["k1", "Hallo", "x"], ["k2", "Baum", "L"]]})
    base = _book(tmp_path / "base.xlsx", {"Texte": [head, ["k1", "Hi", "x"], ["k2", "Baum", "y"]]})
    right = _book(tmp_path / "right.xlsx", {"Texte": [head, ["k1", "Hi", "x"], ["k2", "Baum", "R"]]})
    out = str(tmp_path / "out.xlsx") if result else base
    if result == "existing":
        _book(out, {"Texte": [["old"]]})
    view = win.open_merge3(left, base, right, out if result else "")
    assert _wait(lambda: bool(view._matrix) and view.status.currentMessage().startswith("비교 완료"))
    return view, out


@pytest.mark.parametrize("result", ["existing", "missing"])
def test_three_file_save_stops_when_the_result_changes_behind_a_question(win, tmp_path, dialogs, result):
    view, out = _open3(win, tmp_path, result)
    pending = view.pending_cells()
    assert pending
    dialogs.on_question = lambda: _book(out, {"Texte": [["written elsewhere"]]})
    view._save()
    # 값으로 바뀌는 수식 수를 함께 적으려고 수식 위치를 읽은 뒤에 묻는다
    assert _wait(lambda: any(d[0] == "question" for d in dialogs)), "빠지는 변경을 묻는 창이 떠야 한다"
    assert _wait(lambda: not view._save_in_flight and len(dialogs) > 1)
    assert _values(out) == [["written elsewhere"]], "질문하는 동안 외부에서 저장한 내용을 덮어썼다"
    assert _stopped(dialogs, out), dialogs
    assert view.pending_cells() == pending and not view._result_saved
    assert view.panels["b"].save_btn.isEnabled()
    assert not [n for n in _names(tmp_path) if ".em3_" in n or n.endswith(".tmp")]

    dialogs.on_question = None
    dialogs.clear()
    view._run_refresh()
    assert _wait(lambda: view.status.currentMessage().startswith("비교 완료"))
    view._save()
    assert _wait(lambda: not view._save_in_flight and view._result_saved)
    assert _values(out)[1] == ["k1", "Hallo", "x"]


def test_three_file_save_stops_when_the_middle_file_changes_while_saving(win, tmp_path, dialogs, monkeypatch):
    view, base = _open3(win, tmp_path, "")
    view._auto_merge()
    pending = view.pending_cells()
    assert pending
    outside = _touch_before_replace(monkeypatch, lambda: _outside(base, "Texte", ("k9", "Neu", "z")))
    view._save()
    assert _wait(lambda: not view._save_in_flight and dialogs)
    assert _values(base) == outside[0] and _stopped(dialogs, base)
    assert view.pending_cells() == pending


@pytest.mark.parametrize("three", [False, True])
def test_a_file_changed_before_saving_is_reported_the_same_way(win, tmp_path, dialogs, three):
    """저장을 시작할 때 막는 안내도 2파일과 3파일이 같다 — 창과 상태바에 함께 남긴다."""
    if three:
        view, path = _open3(win, tmp_path, "")
        view._auto_merge()
        outside, save = _outside(path, "Texte", ("k9", "Neu", "z")), view._save
    else:
        view, _a, path = _open_pair(win, tmp_path)
        view._staged[(1, 2)] = DIR_A2B
        outside, save = _outside(path, "Orders", ("9", "z", "1")), lambda: view._save_staged("b")
    save()
    assert _stopped(dialogs, path) and not win.is_writing(), dialogs
    assert view.status.currentMessage() == "파일이 외부에서 변경되었습니다. 새로고침(F5)하세요."
    assert _values(path, "Texte" if three else "Orders") == outside


def test_outside_change_right_after_the_save_is_noticed_next_time(win, tmp_path, dialogs):
    """저장 완료 처리가 늦게 돌아도, 앱이 쓴 뒤 외부에서 바뀐 것을 앱이 쓴 것으로 보지 않는다."""
    view, base = _open3(win, tmp_path, "")
    view._auto_merge()
    view._save()
    assert view._merge_worker.wait(20000)            # 완료 신호는 아직 처리하지 않았다
    outside = _outside(base, "Texte", ("k9", "Neu", "z"))
    assert _wait(lambda: not view._save_in_flight)
    dialogs.clear()
    role = view._saving_role
    view._targets[role][0].update(view._targets[role][1])
    view._save(role)
    assert _wait(lambda: not view._save_in_flight and dialogs)
    assert _values(base) == outside and _stopped(dialogs, base), dialogs


# ── 4) 업데이트 설치 ──────────────────────────────────────────────────────────

MANIFEST = {"version": "9999", "url": "https://example.invalid/Setup.exe", "sha256": "", "notes": ""}


class _Download(QObject):
    """내려받기 대역 — 네트워크를 쓰지 않는다."""
    progress = pyqtSignal(int, int)
    error = pyqtSignal(str)
    done = pyqtSignal(str)
    finished = pyqtSignal()
    made: list = []

    def __init__(self, *_a):
        super().__init__()
        _Download.made.append(self)

    def start(self):
        pass

    def cancel(self):
        pass

    def isRunning(self):
        return False


@pytest.fixture
def update(win, tmp_path, monkeypatch):
    """업데이트를 받기 시작한 상태 → (설치를 시작한 파일 목록, 받기를 끝내는 함수)."""
    from excelmerge import updater
    _Download.made = []
    getattr(updater, "_ready", {}).clear()
    started, quits = [], []
    setup = tmp_path / "Setup.exe"
    setup.write_bytes(b"installer")
    monkeypatch.setattr(updater, "UpdateDownloadWorker", _Download)
    monkeypatch.setattr(updater, "apply_update", lambda p: started.append((p, win.isVisible())) or True)
    monkeypatch.setattr(QApplication, "quit", staticmethod(lambda: quits.append(1)))

    class U:
        pass
    u = U()
    u.started, u.quits, u.setup, u.mod = started, quits, str(setup), updater
    u.begin = lambda: updater._download_and_apply(win, dict(MANIFEST))
    u.finish = lambda: _Download.made[-1].done.emit(str(setup))
    yield u
    getattr(updater, "_ready", {}).clear()
    win._update_dl_worker = None


def test_update_without_pending_merges_closes_through_the_window(win, update, discard_answer):
    view = win.tabs.currentWidget()
    update.begin()
    update.finish()
    assert update.started == [(update.setup, True)] and update.quits
    assert not win.isVisible() and view._closing, "창 닫기 경로를 거치지 않았다"
    assert not discard_answer.calls


def test_declining_keeps_the_app_and_the_installer(win, update, tmp_path, discard_answer):
    view, _a, b = _open_pair(win, tmp_path)
    before = _values(b, "Orders")
    view._staged[(1, 2)] = DIR_A2B
    win._new_tab()                                   # 준비는 뒤에 숨은 탭에 있다
    discard_answer.answer = False
    update.begin()
    update.finish()
    assert len(discard_answer.calls) == 1 and "셀이 1개" in discard_answer.calls[0][1]
    assert not update.started and not update.quits
    assert win.isVisible() and view._staged and not view._closing
    assert os.path.exists(update.setup)
    assert "업데이트 설치가 취소" in win.status.currentMessage()

    # 나중에 설치 — 다시 받지 않는다
    discard_answer.answer = True
    downloads = len(_Download.made)
    update.begin()
    assert len(_Download.made) == downloads, "받아 둔 파일이 있는데 다시 받았다"
    assert update.started == [(update.setup, True)] and not win.isVisible()
    assert _values(b, "Orders") == before
    assert len(discard_answer.calls) == 2, "닫으면서 같은 것을 다시 물었다"


def test_kept_installer_that_was_altered_is_downloaded_again(win, update, discard_answer, monkeypatch):
    monkeypatch.setattr(win, "confirm_update", lambda: False)
    update.begin()
    update.finish()
    with open(update.setup, "ab") as f:
        f.write(b"!")
    update.begin()
    assert len(_Download.made) == 2 and not update.started


def test_kept_installer_can_be_installed_offline(win, update, dialogs, monkeypatch):
    monkeypatch.setattr(update.mod.sys, "frozen", True, raising=False)
    monkeypatch.setattr(win, "confirm_update", lambda: False)
    update.begin()
    update.finish()
    monkeypatch.undo()
    monkeypatch.setattr(update.mod.sys, "frozen", True, raising=False)
    monkeypatch.setattr(QMessageBox, "question", staticmethod(lambda *a, **k: QMessageBox.Yes))
    monkeypatch.setattr(QApplication, "quit", staticmethod(lambda: None))
    started = []
    monkeypatch.setattr(update.mod, "apply_update", lambda p: started.append(p) or True)
    update.mod._on_manifest(win, None, silent=False)
    assert started == [update.setup]


def test_every_window_is_asked(win, update, tmp_path, qapp, discard_answer):
    from excelmerge.main_window import MainWindow
    other = MainWindow()
    other.show()
    try:
        view, *_ = _open_pair(other, tmp_path)
        view._staged[(1, 2)] = DIR_A2B
        discard_answer.answer = False
        update.begin()
        update.finish()
        assert discard_answer.calls and not update.started
        assert win.isVisible() and other.isVisible()
        discard_answer.answer = True
        update.begin()
        assert update.started and not win.isVisible() and not other.isVisible()
    finally:
        discard_answer.answer = True
        other.close()
        other.deleteLater()
        qapp.processEvents()


def test_update_waits_for_a_running_save(win, update, tmp_path, dialogs, monkeypatch):
    view, _a, b = _open_pair(win, tmp_path)
    view._staged[(1, 2)] = DIR_A2B
    entered, resume, real = threading.Event(), threading.Event(), workers._write_patches_to_file

    def slow(*a, **k):
        entered.set()
        assert resume.wait(20)
        return real(*a, **k)
    monkeypatch.setattr(workers, "_write_patches_to_file", slow)
    update.begin()
    try:
        view._save_staged("b")
        assert entered.wait(10)
        update.finish()
        assert not _wait(lambda: update.started or update.quits, 0.7), "저장이 끝나기 전에 설치를 시작했다"
        assert win.isVisible() and "업데이트를 설치합니다" in win.status.currentMessage()
    finally:
        resume.set()
    assert _wait(lambda: update.quits)
    assert _values(b, "Orders")[1] == ["S-1", "Lyon", "10"], "저장이 중단됐다"
    assert ("information", "저장 완료") in [d[:2] for d in dialogs]
    assert len(update.started) == 1


def test_update_waits_while_another_dialog_is_open(win, update, qapp):
    """다른 질문 창 뒤에서 앱을 닫으면 대답한 뒤의 일이 닫힌 화면에서 이어진다."""
    update.begin()
    box = QDialog(win)
    box.setModal(True)
    box.show()
    qapp.processEvents()
    update.finish()
    assert not _wait(lambda: update.started, 0.6)
    box.close()
    assert _wait(lambda: update.started and update.quits)


def test_closing_the_window_cancels_the_waiting_install(win, update, qapp):
    update.begin()
    box = QDialog(win)
    box.setModal(True)
    box.show()
    qapp.processEvents()
    update.finish()
    win.close()
    box.close()
    assert not _wait(lambda: update.started, 0.6)


def test_installer_that_does_not_start_keeps_the_app(win, update, dialogs, monkeypatch):
    monkeypatch.setattr(update.mod, "apply_update", lambda p: False)
    update.begin()
    update.finish()
    assert win.isVisible() and not update.quits
    assert [d for d in dialogs if d[1] == "업데이트 실패"]


def test_update_is_not_installed_while_another_instance_is_open(win, update, dialogs, monkeypatch):
    """설치 파일은 따로 실행한 창을 묻지 않고 닫는다 — 그 창의 병합 준비가 사라진다."""
    monkeypatch.setattr(update.mod, "_other_instance_open", lambda: True)
    update.begin()
    update.finish()
    assert win.isVisible() and not update.started and os.path.exists(update.setup)
    assert "다른 ExcelMerge 창" in dialogs[-1][2]


def test_failed_download_is_reported(win, update, dialogs):
    """진행 창을 닫을 때도 canceled 가 나와, 다운로드 실패를 사용자의 취소로 보고 알리지 않았다."""
    update.begin()
    _Download.made[-1].error.emit("timed out")
    assert [d for d in dialogs if d[1] == "업데이트 실패" and "timed out" in d[2]]
    assert win.isVisible()


def test_download_finished_at_the_moment_of_cancelling_is_not_installed(win, update, dialogs):
    from PyQt5.QtWidgets import QProgressDialog
    update.begin()
    win.findChildren(QProgressDialog)[-1].canceled.emit()
    update.finish()
    assert win.isVisible() and not update.started and not dialogs


def test_answering_no_later_cancels_the_waiting_install(win, update, qapp, monkeypatch):
    update.begin()
    box = QDialog(win)
    box.setModal(True)
    box.show()
    qapp.processEvents()
    update.finish()
    monkeypatch.setattr(update.mod.sys, "frozen", True, raising=False)
    monkeypatch.setattr(QMessageBox, "question", staticmethod(lambda *a, **k: QMessageBox.No))
    update.mod._on_manifest(win, dict(MANIFEST), silent=False)
    box.close()
    assert not _wait(lambda: update.started, 0.6) and win.isVisible()


@windows
def test_windows_of_other_processes_are_counted_by_program(tmp_path):
    from excelmerge import updater
    assert updater._windows_of_exe(str(tmp_path / "None.exe")) == 0
