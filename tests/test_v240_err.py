# -*- coding: utf-8 -*-
"""열지 못하거나 저장하지 못한 파일의 안내(v240) — 어느 파일이 왜 안 되는지, 무엇을 하면 되는지.

  · 원인은 예외의 글자가 아니라 실패한 뒤 그 파일을 다시 살펴 정한다. 모르면 단정하지 않고 원문을 붙인다.
  · 읽기에 실패하면 앞 파일의 표를 새 경로 아래에 남기지 않는다. 병합 준비와 저장 실패는 그대로 둔다.
  · 폴더를 열 수 없으면 빈 폴더로 보지 않는다. 읽지 못한 파일은 이유와 함께 알린다.
모두 합성 데이터다.
"""
import errno
import json
import os
import ssl
import stat
import struct
import subprocess
import time
import urllib.error
import zipfile
import zlib

import openpyxl
import pytest
from PyQt5.QtCore import QThread
from PyQt5.QtWidgets import QApplication, QMessageBox

from excelmerge import diff3_workers, file_errors, prefs, workers
from excelmerge.constants import DIR_A2B, DIR_B2A
from excelmerge.diff3_view import Diff3View
from excelmerge.diff_view import DiffView
from excelmerge.folder_view import FolderCompareView
from excelmerge.loaders import load_values_any
from excelmerge.statusbar import StatusBar

windows = pytest.mark.skipif(os.name != "nt", reason="Windows 오류 번호")


# ── 자료 ─────────────────────────────────────────────────────────────────────

def _book(path, city, sheets=("Lager",)):
    """재고표 — city 만 다른 짝을 만든다."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name in sheets:
        ws = wb.create_sheet(name)
        for row in (["SKU", "Ort"], ["K-1", city + "1"], ["K-2", city + "2"]):
            ws.append(row)
    wb.save(str(path))
    return str(path)


def _edit_zip(src, dst, name, edit):
    with zipfile.ZipFile(src) as z, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as out:
        for item in z.namelist():
            data = z.read(item)
            out.writestr(item, edit(data) if item == name else data)
    return str(dst)


def _half_sheet(src, dst, number=1):
    return _edit_zip(src, dst, f"xl/worksheets/sheet{number}.xml", lambda d: d[:len(d) // 2])


def _ole(streams):
    """작은 OLE 복합 파일(암호로 저장한 통합 문서와 옛 Office 문서의 겉모양). 스트림은 4096 바이트로 채운다."""
    none, end = 0xFFFFFFFF, 0xFFFFFFFE
    fat, body, starts = [0xFFFFFFFD, end], b"", []         # 섹터 0 = FAT, 1 = 디렉터리
    for data in streams.values():
        starts.append(len(fat))
        fat += [len(fat) + i + 1 for i in range(7)] + [end]
        body += data.ljust(4096, b"\0")

    def entry(name, kind, right, child, start, size):
        raw = name.encode("utf-16-le") + b"\0\0"
        return (raw.ljust(64, b"\0") + struct.pack("<HBBIII", len(raw), kind, 1, none, right, child)
                + bytes(36) + struct.pack("<IQ", start, size))
    names = list(streams)
    table = entry("Root Entry", 5, none, 1, end, 0)
    for i, name in enumerate(names):
        table += entry(name, 2, i + 2 if i + 1 < len(names) else none, none, starts[i], 4096)
    head = (b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + bytes(16) + struct.pack("<HHHHH", 0x3E, 3, 0xFFFE, 9, 6) + bytes(6)
            + struct.pack("<IIIIIIIIII", 0, 1, 1, 0, 4096, end, 0, end, 0, 0) + b"\xff" * 432)
    return head + struct.pack("<128I", *fat, *[none] * (128 - len(fat))) + table.ljust(512, b"\0") + body


def _encrypted():
    return _ole({"EncryptionInfo": struct.pack("<HHI", 4, 4, 0x40) + b"<encryption/>",
                 "EncryptedPackage": struct.pack("<Q", 4000) + b"\x5a" * 4000})


def _lock(path):
    """다른 프로그램처럼 아무것도 공유하지 않고 연다 → 닫는 함수."""
    import ctypes
    k = ctypes.WinDLL("kernel32", use_last_error=True)
    k.CreateFileW.restype = ctypes.c_void_p
    h = k.CreateFileW(ctypes.c_wchar_p(str(path)), 0xC0000000, 0, None, 3, 0, None)
    assert h != ctypes.c_void_p(-1).value
    return lambda: k.CloseHandle(ctypes.c_void_p(h))


@pytest.fixture
def deny():
    """모두에게 읽기를 거부한다. 끝나면 되돌린다."""
    done = []

    def icacls(*args):
        subprocess.run(["icacls", *map(str, args)], capture_output=True, check=True, creationflags=0x08000000)

    def go(path):
        icacls(path, "/deny", "*S-1-1-0:(RD)")
        done.append(path)
        try:
            (os.scandir if os.path.isdir(path) else open)(path).close()
        except PermissionError:
            return
        pytest.skip("이 계정은 거부한 파일도 읽을 수 있다")
    yield go
    for p in done:
        icacls(p, "/remove:d", "*S-1-1-0")


def _reason(path, exc=None):
    """path 를 실제로 읽다 난 오류의 (원인, 할 일)."""
    if exc is None:
        with pytest.raises(Exception) as caught:
            load_values_any(str(path))
        exc = caught.value
    return file_errors.read_reason(exc, str(path))


# ── 1) 원인 ──────────────────────────────────────────────────────────────────

def _write(path, data):
    path.write_bytes(data)
    return path


CONTENT = [
    ("leer.xlsx", b"", "빈 파일(0바이트)입니다."),
    ("ventes.json", b"", "빈 파일(0바이트)입니다."),
    ("export.xlsx", "SKU,Ort\nK-1,Köln\n".encode(), "지원하는 Excel 통합 문서 형식이 아닙니다."),
    ("report.xls", b"<html><table><tr><td>SKU</td></tr></table></html>", "지원하는 Excel 통합 문서 형식이 아닙니다."),
    ("notes.txt", b"SKU,Ort\n", "지원하지 않는 파일 형식입니다."),
    ("scan.pdf", b"%PDF-1.7\n", "지원하지 않는 파일 형식입니다."),
    ("brief.doc", _ole({"WordDocument": b"x"}), "지원하지 않는 파일 형식입니다."),
    ("payroll.xlsx", _encrypted(), "암호화된 통합 문서입니다."),
    ("payroll.xlsb", _encrypted(), "암호화된 통합 문서입니다."),
    ("old.xlsx", _ole({"WordDocument": b"x"}), "파일 확장자(.xlsx)와 실제 형식이 다릅니다."),
    ("ventes2.json", b'[{"SKU": 1},\n {"SKU": }]', "JSON 형식이 올바르지 않습니다(2행 10열)."),
]


@pytest.mark.parametrize("name,data,cause", CONTENT, ids=[c[0] for c in CONTENT])
def test_content_problems_are_named(tmp_path, name, data, cause):
    got, todo = _reason(_write(tmp_path / name, data))
    assert got == cause and todo


def test_an_xlsx_renamed_to_xls_says_the_extension_differs(tmp_path):
    book = _book(tmp_path / "a.xlsx", "Köln")
    os.rename(book, tmp_path / "a.xls")
    assert _reason(tmp_path / "a.xls")[0] == "파일 확장자(.xls)와 실제 형식이 다릅니다."


def test_a_truncated_workbook_is_damaged(tmp_path):
    data = open(_book(tmp_path / "a.xlsx", "Köln"), "rb").read()
    assert _reason(_write(tmp_path / "half.xlsx", data[:len(data) // 2])) == file_errors._BROKEN


@pytest.mark.parametrize("exc", [zipfile.BadZipFile("File is not a zip file"), zlib.error("invalid block type")],
                         ids=["BadZipFile", "zlib"])
def test_a_workbook_that_became_whole_is_not_called_damaged(tmp_path, exc):
    # 다른 프로그램이 쓰는 도중에 읽어 실패했다 — 지금은 멀쩡한 파일이다
    cause, todo = _reason(_book(tmp_path / "a.xlsx", "Köln"), exc)
    assert cause == "파일이 손상되었거나 저장 중일 수 있습니다." and "새로고침(F5)" in todo


def test_missing_file_folder_and_long_path(tmp_path):
    assert _reason(tmp_path / "gone.xlsx")[0] == "파일을 찾을 수 없습니다."
    (tmp_path / "dir.xlsx").mkdir()
    assert _reason(tmp_path / "dir.xlsx")[0] == "파일이 아니라 폴더입니다."
    deep = os.path.join(tmp_path, *["d" * 60] * 5, "a.xlsx")
    assert "경로가 너무 깁니다." in _reason(deep)[0]


@windows
def test_unreachable_drive_and_share():
    drive = next(f"{c}:\\" for c in "QPOBA" if not os.path.isdir(f"{c}:\\"))
    for path in (drive + "a.xlsx", r"\\127.0.0.1\em_no_such_share\a.xlsx"):
        assert _reason(path)[0] == "드라이브 또는 네트워크 위치에 연결할 수 없습니다."


@windows
def test_locked_and_forbidden_files_are_told_apart(tmp_path, deny):
    locked, denied = _book(tmp_path / "locked.xlsx", "Köln"), _book(tmp_path / "denied.xlsx", "Köln")
    release = _lock(locked)
    try:
        assert _reason(locked) == file_errors._USED
    finally:
        release()
    deny(denied)
    assert _reason(denied) == file_errors._NO_READ


def test_a_lock_released_meanwhile_is_still_reported_as_a_lock(tmp_path):
    book = _book(tmp_path / "a.xlsx", "Köln")
    if os.name == "nt":
        assert _reason(book, OSError(13, "used", book, 32)) == file_errors._USED
    assert _reason(book, OSError(errno.ENOSPC, "No space left on device")) == file_errors._FULL


def test_unknown_errors_keep_the_original_text(tmp_path):
    book = _book(tmp_path / "a.xlsx", "Köln")
    f = file_errors.read_failure(KeyError("xl/theme.xml"), book, "A 파일을")
    head, _, last = f.rpartition("\n")
    assert last == "오류 정보: KeyError: 'xl/theme.xml'"
    assert head.startswith(f"A 파일을 불러오지 못했습니다.\n{book}\n\n") and "파일이 손상되었거나" in head
    assert f.line == "A 파일을 불러오지 못했습니다: a.xlsx"


def test_the_first_reader_error_is_shown_not_the_fallback(tmp_path):
    # .xls 를 다시 읽는 openpyxl 의 'does not support the old .xls file format' 은 원인이 아니다
    p = _write(tmp_path / "old.xls", _ole({"WordDocument": b"x"}))
    with pytest.raises(Exception) as caught:
        load_values_any(str(p))
    assert "openpyxl" in str(caught.value)
    assert "openpyxl" not in file_errors.read_failure(caught.value, str(p))


def test_text_file_problems_name_the_side(tmp_path):
    p = _write(tmp_path / "broken.csv", b"\xff\xfe" + "SKU,Ort\n".encode("utf-16-le") + b"\x00")
    with pytest.raises(Exception) as caught:
        load_values_any(str(p))
    assert file_errors.read_failure(caught.value, str(p), "A 파일을") == (
        f"A 파일을 불러오지 못했습니다.\n{p}\n\nUTF-16 인코딩이 손상되었습니다. 원본 파일을 확인하세요.")


def test_csv_problems_name_the_side(tmp_path):
    p = _write(tmp_path / "open_quote.csv", b'SKU,Ort\nK-1,"' + b"x" * (1 << 21))
    with pytest.raises(Exception) as caught:
        load_values_any(str(p))
    f = file_errors.read_failure(caught.value, str(p), "가운데 파일을")
    assert f.startswith(f"가운데 파일을 불러오지 못했습니다.\n{p}\n\n셀이 너무 길거나 따옴표가 닫히지 않았습니다.")


@pytest.mark.parametrize("text, line", [
    ("표 'Lager'의 데이터 행이 모두 삭제되어 저장할 수 없습니다.\n해당 행을 확인하세요.",
     "표 'Lager'의 데이터 행이 모두 삭제되어 저장할 수 없습니다"),
    ("파일을 저장하지 못했습니다. 원래 파일의 보관 위치:\nD:\\x.tmp", "파일을 저장하지 못했습니다"),
])
def test_a_finished_sentence_is_shown_once(tmp_path, text, line):
    """창에는 그 문장만('작업을 완료하지 못했습니다' 를 앞에 붙이지 않는다), 상태바에는 첫 줄만."""
    exc = file_errors.explained(ValueError(text))
    for out in (file_errors.save_failure(exc, str(tmp_path / "a.xlsx")), file_errors.read_failure(exc)):
        assert (out, out.line) == (text, line)


def test_saving_reasons(tmp_path):
    book = _book(tmp_path / "a.xlsx", "Köln")
    fail = lambda e, **k: file_errors.save_failure(e, book, **k)
    assert "디스크 공간이 부족합니다." in fail(OSError(errno.ENOSPC, "No space left on device"))
    assert fail(KeyError("xl/foo.xml")).endswith("오류 정보: KeyError: 'xl/foo.xml'")
    other = _book(tmp_path / "b.xlsx", "Bonn")
    os.remove(other)
    f = fail(FileNotFoundError(2, "No such file", other), sources=(other,))
    assert f.startswith(f"값을 가져올 파일을 불러오지 못했습니다.\n{other}")
    denied = PermissionError(13, "Permission denied", book + ".tmp")
    assert "임시 파일을 만들지 못했습니다" in fail(denied)
    # 이름 바꾸기가 거절된 것은 임시 파일 때문이라고 하지 않는다
    if os.name == "nt":
        denied = PermissionError(13, "Access is denied", book + ".tmp", 5, book)
        assert "다른 프로그램에서 사용 중이거나 쓰기 권한이 없을 수 있습니다." in fail(denied)
    os.chmod(book, stat.S_IREAD)
    try:
        assert "읽기 전용 파일입니다. 파일 속성" in fail(PermissionError(13, "Permission denied", book))
    finally:
        os.chmod(book, stat.S_IWRITE)


@pytest.mark.parametrize("exc,part", [
    (urllib.error.HTTPError("https://example.com/a", 404, "Not Found", None, None), "(HTTP 404)"),
    (urllib.error.URLError("getaddrinfo failed"), "네트워크 연결을 확인"),
    (TimeoutError("timed out"), "네트워크 연결을 확인"),
    (OSError(errno.ENOSPC, "No space left on device"), "디스크 공간이 부족합니다."),
    (urllib.error.HTTPError("https://example.com/a", 407, "Proxy", None, None), "프록시 서버의 인증이 필요"),
    (urllib.error.URLError(ssl.SSLCertVerificationError(1, "self-signed certificate")), "보안 인증서를 확인하지 못했습니다"),
    (ssl.SSLError(1, "wrong version number"), "네트워크 연결을 확인"),
    (PermissionError(13, "Permission denied"), "임시 폴더에 접근하지 못했습니다"),
    (KeyError("x"), "오류 정보: KeyError"),
    (file_errors.explained(ValueError("다운로드한 파일이 손상되었습니다.")), "다운로드한 파일이 손상되었습니다."),
], ids=["http", "url", "timeout", "disk", "proxy", "certificate", "ssl", "denied", "unknown", "explained"])
def test_update_download_reasons(exc, part):
    assert part in file_errors.download_reason(exc)


# ── 2) 정상 파일은 거부하지 않는다 ─────────────────────────────────────────────

def test_files_that_open_today_still_open(tmp_path, monkeypatch):
    monkeypatch.setattr(file_errors, "read_failure", lambda *a, **k: pytest.fail("정상 파일을 거부했다"))
    book = open(_book(tmp_path / "a.xlsx", "Köln"), "rb").read()
    files = {
        "macro.xlsm": book, "template.xltx": book, "attachment.txt": book, "no_extension": book,
        "empty.csv": b"", "latin.csv": "SKU;Ort\nK-1;Köln\n".encode("cp1252"),
        "wide.tsv": "SKU\tOrt\nK-1\tŁódź\n".encode("utf-16"),
        "one.json": json.dumps([{"SKU": "K-1", "Ort": "大阪"}]).encode(),
        "junk.uasset": b"not an asset",
    }
    for name, data in files.items():
        load_values_any(str(_write(tmp_path / name, data)))
    openpyxl.Workbook().save(tmp_path / "blank.xlsx")
    assert load_values_any(str(tmp_path / "blank.xlsx")) == []


# ── 3) 화면 ──────────────────────────────────────────────────────────────────

@pytest.fixture
def boxes(monkeypatch):
    seen = []
    for name in ("information", "warning", "critical"):
        monkeypatch.setattr(QMessageBox, name,
                            staticmethod(lambda _p, title, text, *a, _n=name: seen.append((_n, title, str(text)))))
    monkeypatch.setattr(QMessageBox, "question", staticmethod(lambda *a, **k: QMessageBox.Yes))
    return seen


@pytest.fixture
def opened(qapp, boxes):
    """화면을 만들고 끝나면 닫는다."""
    views = []

    def make(kind):
        views.append(kind(StatusBar()))
        return views[-1]
    yield make
    for v in views:
        if hasattr(v, "shutdown"):
            v.shutdown()
        else:
            _settle(v)
        v.deleteLater()
    qapp.processEvents()


def _settle(view, quiet=0.15, timeout=20.0):
    """읽기 · 비교 · 저장이 모두 끝날 때까지."""
    app = QApplication.instance()
    end, still = time.monotonic() + timeout, None
    while time.monotonic() < end:
        app.processEvents()
        if any(w.isRunning() for w in view.findChildren(QThread)) or getattr(view, "_save_in_flight", False):
            still = None
        else:
            still = still or time.monotonic()
            if time.monotonic() - still > quiet:
                return
        time.sleep(0.005)
    raise AssertionError("시간 초과")


def _cells(view):
    return [[p.table.model().index(r, 1).data() for r in range(min(3, p.table.model().rowCount()))]
            for p in view.panels.values()]


def _items(view):
    return view.status.currentMessage().split("  | ")


def _enter(panel, path):
    panel.path_edit.setText(str(path))
    panel._on_path_entered()


def test_unreadable_second_file_clears_the_old_comparison(opened, boxes, tmp_path):
    a, b = _book(tmp_path / "a.xlsx", "Köln"), _book(tmp_path / "b.xlsx", "Bonn")
    bad = str(_write(tmp_path / "locked.xlsx", _encrypted()))
    v = opened(DiffView)
    v.load_pair(a, b)
    _settle(v)
    assert v._diff_matrix
    _enter(v.panel_b, bad)
    _settle(v)
    assert boxes == [("critical", "오류", f"B 파일을 불러오지 못했습니다.\n{bad}\n\n암호화된 통합 문서입니다. "
                                       "Excel에서 보호를 해제하고 저장한 후 다시 비교하세요.")]
    assert _items(v) == ["B 파일을 불러오지 못했습니다: locked.xlsx", "암호화된 통합 문서입니다."]
    assert _cells(v) == [[], []] and v._raw_data == {"a": [], "b": []} and not v._diff_matrix
    assert v.panel_a.get_path() == a and v.panel_b.get_path() == bad
    v._on_key_col_changed(1)                       # 옛 파일로 다시 비교하지 않는다
    _settle(v)
    assert not v._diff_matrix and _cells(v) == [[], []]
    v._on_key_col_changed(0)
    _enter(v.panel_b, b)
    _settle(v)
    assert _cells(v) == [["Ort", "Köln1", "Köln2"], ["Ort", "Bonn1", "Bonn2"]]


def test_preview_failure_clears_the_table_and_opens_a_box(opened, boxes, tmp_path):
    v = opened(DiffView)
    v.load_pair(_book(tmp_path / "a.xlsx", "Köln"))
    _settle(v)
    assert _cells(v)[0]
    _enter(v.panel_a, _write(tmp_path / "empty.xlsx", b""))
    _settle(v)
    assert _items(v) == ["A 파일을 불러오지 못했습니다: empty.xlsx", "빈 파일(0바이트)입니다."]
    assert [(k, t) for k, t, _x in boxes] == [("critical", "오류")]
    assert _cells(v) == [[], []] and not v.find_edit.isEnabled()


def test_entering_a_missing_path_changes_nothing(opened, boxes, tmp_path):
    v = opened(DiffView)
    v.load_pair(_book(tmp_path / "a.xlsx", "Köln"), _book(tmp_path / "b.xlsx", "Bonn"))
    _settle(v)
    v._staged[(1, 1)] = DIR_A2B
    before, message = _cells(v), v.status.currentMessage()
    _enter(v.panel_b, tmp_path / "gone.xlsx")
    _settle(v)
    kind, title, text = boxes.pop()
    assert (kind, title) == ("warning", "알림") and text.startswith(f"파일 또는 폴더를 찾을 수 없습니다.\n{tmp_path}")
    assert not boxes and _cells(v) == before and v._staged and v.status.currentMessage() == message


def test_staged_cells_survive_a_visit_to_a_damaged_sheet(opened, boxes, tmp_path):
    a = _book(tmp_path / "a.xlsx", "Köln", ("Nord", "Süd"))
    b = _half_sheet(_book(tmp_path / "whole.xlsx", "Bonn", ("Nord", "Süd")), tmp_path / "b.xlsx", 2)
    v = opened(DiffView)
    v.load_pair(a, b)
    _settle(v)
    v._staged[(1, 1)] = DIR_B2A
    v._set_buttons_enabled(True)
    v.sheet_tabs.setCurrentIndex(1)
    _settle(v)
    assert len(boxes) == 1 and _cells(v) == [[], []]
    v.sheet_tabs.setCurrentIndex(0)
    _settle(v)
    assert v._staged == {(1, 1): DIR_B2A} and _cells(v)[1] == ["Ort", "Bonn1", "Bonn2"]


@pytest.mark.parametrize("side,direction", [("a", DIR_B2A), ("b", DIR_A2B)])
def test_failed_save_names_its_own_file_and_keeps_everything(opened, boxes, tmp_path, monkeypatch, side, direction):
    paths = {"a": _book(tmp_path / "a.xlsx", "Köln"), "b": _book(tmp_path / "b.xlsx", "Bonn")}
    v = opened(DiffView)
    v.load_pair(paths["a"], paths["b"])
    _settle(v)

    def full(*_a, **_k):
        raise OSError(errno.ENOSPC, "No space left on device")
    monkeypatch.setattr(workers, "_write_patches_to_file", full)
    v._staged[(1, 1)] = direction
    before = _cells(v)
    v._save_staged(side)
    _settle(v)
    assert [t.split("\n")[1] for _k, _t, t in boxes] == [paths[side]]
    assert _items(v) == [f"파일을 저장하지 못했습니다: {side}.xlsx", "디스크 공간이 부족합니다."]
    assert v._staged == {(1, 1): direction} and _cells(v) == before


def test_sentences_from_the_writer_are_shown_as_they_are(opened, boxes, tmp_path):
    b = _book(tmp_path / "b.xlsx", "Bonn")
    csv = _write(tmp_path / "long.csv", ("SKU,Ort\nK-1," + "x" * 40000 + "\nK-2,Köln2\n").encode())
    v = opened(DiffView)
    v.load_pair(str(csv), b)
    _settle(v)
    v._staged[(1, 1)] = DIR_A2B
    v._save_staged("b")
    _settle(v)
    text = boxes[-1][2]
    assert "최대 글자 수(32,767자)를 초과" in text and "오류 정보" not in text


# 3파일

def _three(opened, tmp_path, right=None, sheets=("Lager",)):
    v = opened(Diff3View)
    paths = [_book(tmp_path / f"{n}.xlsx", c, sheets) for n, c in (("l", "Köln"), ("b", "Bonn"), ("r", "Ulm"))]
    paths[2] = right or paths[2]
    v.load3(*paths)
    _settle(v)
    return v, paths


@pytest.mark.parametrize("index,who", [(0, "왼쪽"), (1, "가운데"), (2, "오른쪽")])
def test_three_way_names_the_chosen_file_not_the_copy(opened, boxes, tmp_path, index, who):
    paths = [_book(tmp_path / f"{n}.xlsx", "Köln") for n in "lbr"]
    paths[index] = str(_write(tmp_path / "bad.xlsx", _encrypted()))
    v = opened(Diff3View)
    v.load3(*paths)
    _settle(v)
    (_kind, _title, text), = boxes
    assert text.startswith(f"{who} 파일을 불러오지 못했습니다.\n{paths[index]}\n\n암호화된 통합 문서입니다.")
    assert _items(v) == [f"{who} 파일을 불러오지 못했습니다: bad.xlsx", "암호화된 통합 문서입니다."]
    assert _cells(v) == [[], [], []] and not v._matrix


@windows
def test_three_way_locked_file(opened, boxes, tmp_path):
    bad = _book(tmp_path / "bad.xlsx", "Köln")
    release = _lock(bad)
    try:
        v, _paths = _three(opened, tmp_path, right=bad)
    finally:
        release()
    assert _items(v) == ["오른쪽 파일을 불러오지 못했습니다: bad.xlsx", "다른 프로그램에서 사용 중인 파일입니다."]


def test_three_way_damaged_sheet_does_not_show_the_previous_one(opened, boxes, tmp_path):
    names = ("Nord", "Süd")
    bad = _half_sheet(_book(tmp_path / "whole.xlsx", "Ulm", names), tmp_path / "bad.xlsx", 2)
    v, _paths = _three(opened, tmp_path, right=bad, sheets=names)
    assert _cells(v)[0] == ["Ort", "Köln1", "Köln2"]
    v.sheet_tabs.setCurrentIndex(1)
    _settle(v)
    assert _cells(v) == [[], [], []] and v._raw == ([], [], [])
    v.sheet_tabs.setCurrentIndex(0)
    _settle(v)
    assert _cells(v)[0] == ["Ort", "Köln1", "Köln2"]


def test_three_way_failed_save(opened, boxes, tmp_path, monkeypatch):
    v, paths = _three(opened, tmp_path)

    def drop(*_a, **_k):
        raise OSError(errno.ENOSPC, "No space left on device")
    monkeypatch.setattr(diff3_workers, "write_merge3", drop)
    v._staged[(1, 1)] = "l"
    before = _cells(v)
    v._save("b")
    _settle(v)
    assert boxes[-1][2].startswith(f"파일을 저장하지 못했습니다.\n{paths[1]}\n\n디스크 공간이 부족합니다.")
    assert _items(v)[0] == "파일을 저장하지 못했습니다: b.xlsx"
    assert v._staged and _cells(v) == before


def test_three_way_save_names_the_file_it_could_not_read(qapp, tmp_path, monkeypatch):
    # 결과 파일을 따로 받은 병합은 양옆을 사본 없이 읽는다 — 그 파일이 없어졌는데 결과 파일이 없다고 하지 않는다
    out, gone = _book(tmp_path / "out.xlsx", "Köln"), str(tmp_path / "theirs.xlsx")
    monkeypatch.setattr(diff3_workers, "write_merge3", lambda *_a, **_k: open(gone, "rb"))
    w = diff3_workers.Merge3Worker("base.xlsx", out, [], {"l": gone})
    seen = []
    w.error.connect(seen.append)
    w.run()
    assert seen[0].startswith(f"값을 가져올 파일을 불러오지 못했습니다.\n{gone}\n\n파일을 찾을 수 없습니다.")


@pytest.mark.parametrize("kind", [DiffView, Diff3View])
def test_other_errors_do_not_clear_a_finished_comparison(opened, boxes, tmp_path, kind):
    paths = [_book(tmp_path / f"{i}.xlsx", c) for i, c in enumerate(("Köln", "Bonn", "Ulm"))]
    v = opened(kind)
    (v.load3 if kind is Diff3View else v.load_pair)(*paths[:3 if kind is Diff3View else 2])
    _settle(v)
    before = _cells(v)
    v._on_error("계산 오류")
    assert boxes[-1][2] == "작업을 완료하지 못했습니다.\n\n계산 오류" and _cells(v) == before


def test_staged_cells_are_not_saved_over_another_file_after_a_failed_read(opened, boxes, tmp_path):
    """두 번째 시트를 읽지 못한 뒤 경로칸을 고치고 저장해도, 준비한 파일이 아닌 곳에 쓰지 않는다."""
    names = ("Lager", "Extra")
    a = _book(tmp_path / "a.xlsx", "Köln", names)
    b = _half_sheet(_book(tmp_path / "whole.xlsx", "Bonn", names), tmp_path / "b.xlsx", 2)
    other = _book(tmp_path / "copy.xlsx", "Köln", names)
    v = opened(DiffView)
    v.load_pair(a, b)
    _settle(v)
    v._staged[(1, 1)] = DIR_B2A
    v.sheet_tabs.setCurrentIndex(1)
    _settle(v)
    assert not v._diff_matrix and v._compared_paths
    before = [open(p, "rb").read() for p in (a, other)]
    boxes.clear()
    v.panel_a.path_edit.setText(other)
    v._save_staged("a")
    _settle(v)
    assert boxes[0][0] != "information" and [open(p, "rb").read() for p in (a, other)] == before
    boxes.clear()
    v.panel_a.path_edit.setText(a)
    v._save_staged("a")
    _settle(v)
    assert load_values_any(a, None, "Lager")[1][1] == "Bonn1"


@windows
def test_changing_the_key_while_a_failing_read_runs(opened, boxes, tmp_path):
    """읽는 동안 키를 바꾼 뒤 읽기에 실패하면 앞 시트의 원본으로 새 시트의 표를 만들지 않는다."""
    names = ("Lager", "Extra")
    a = _book(tmp_path / "a.xlsx", "Köln", names)
    b = _half_sheet(_book(tmp_path / "whole.xlsx", "Bonn", names), tmp_path / "b.xlsx", 2)
    v = opened(DiffView)
    v.load_pair(a, b)
    _settle(v)
    v.sheet_tabs.setCurrentIndex(1)
    v._on_key_col_changed(-1)
    _settle(v)
    assert _cells(v) == [[], []] and not v._diff_matrix and v._raw_data == {"a": [], "b": []}


def test_a_refused_path_is_put_back(opened, boxes, tmp_path):
    v = opened(DiffView)
    a, b = _book(tmp_path / "a.xlsx", "Köln"), _book(tmp_path / "b.xlsx", "Bonn")
    v.load_pair(a, b)
    _settle(v)
    before = _cells(v)
    _enter(v.panel_b, tmp_path / "gone.xlsx")
    assert boxes[-1][0] == "warning" and v.panel_b.get_path() == b
    v._run_refresh()
    _settle(v)
    assert _cells(v) == before


def test_three_way_missing_file_opens_a_box(opened, boxes, tmp_path):
    paths = [_book(tmp_path / f"{i}.xlsx", c) for i, c in enumerate(("Köln", "Bonn"))]
    v = opened(Diff3View)
    v.load3(paths[0], str(tmp_path / "gone.xlsx"), paths[1])
    _settle(v)
    assert boxes[-1][2].startswith(f"가운데 파일을 불러오지 못했습니다.\n{tmp_path / 'gone.xlsx'}\n\n파일을 찾을 수 없습니다.")
    assert _items(v)[0] == "가운데 파일을 불러오지 못했습니다: gone.xlsx"


# ── 4) 폴더 ──────────────────────────────────────────────────────────────────

@pytest.fixture
def folders(tmp_path):
    data = open(_book(tmp_path / "book.xlsx", "Köln"), "rb").read()
    a, b = tmp_path / "2025", tmp_path / "2026"
    for d in (a, b):
        (d / "Filiale").mkdir(parents=True)
        for name in ("same.xlsx", "Filiale/in.xlsx"):
            _write(d / name, data)
    return a, b


def _scan(opened, a, b):
    v = opened(FolderCompareView)
    v.set_folders(str(a), str(b))
    _settle(v)
    return v


def _states(v):
    return {e.rel_path.replace("\\", "/"): e.status for e in v._entries}


def test_a_folder_that_disappeared_is_not_an_empty_folder(opened, folders, tmp_path):
    a, b = folders
    v = _scan(opened, a, b)
    assert set(_states(v).values()) == {"same"}
    os.rename(b, tmp_path / "moved")
    v._on_refresh()
    _settle(v)
    assert _items(v) == ["폴더를 불러오지 못했습니다: 2026", "폴더를 찾을 수 없습니다."] and v._entries == []


@windows
def test_a_folder_that_cannot_be_listed(opened, folders, deny):
    a, b = folders
    deny(b)
    v = _scan(opened, a, b)
    assert _items(v) == ["폴더를 불러오지 못했습니다: 2026", "폴더에 접근할 수 없습니다."] and v._entries == []


@windows
def test_unread_files_and_subfolders_are_reported(opened, folders, deny):
    a, b = folders
    release = _lock(b / "same.xlsx")
    deny(b / "Filiale")
    try:
        v = _scan(opened, a, b)
    finally:
        release()
    assert _items(v)[1:] == ["⚠ 읽지 못한 파일 1개(변경으로 표시): same.xlsx",
                             "⚠ 열지 못한 폴더 1개(파일 목록에서 제외): Filiale(B)"]
    entry = next(e for e in v._entries if e.name == "same.xlsx")
    assert entry.status == "modified" and entry.error == (
        "B 파일을 읽지 못해 변경으로 표시합니다. 다른 프로그램에서 사용 중인 파일입니다.")
    assert list(_states(v)) == ["same.xlsx"], "열지 못한 폴더 안의 파일은 반대쪽에서도 뺀다"
    tips = [t.toolTip(0) for t, _b in v._pairs]
    assert any(t.endswith("\n" + entry.error) for t in tips)
    v._on_refresh()                            # 잠금이 풀렸다
    _settle(v)
    assert _states(v)["same.xlsx"] == "same" and "읽지 못한 파일" not in v.status.currentMessage()


def test_late_error_of_an_old_scan_is_dropped(opened, folders):
    a, b = folders
    v = _scan(opened, a, b)
    before = v.status.currentMessage()
    v._on_scan_error(file_errors.folder_failure(str(a / "gone")), v._scan_token - 1)
    assert v.status.currentMessage() == before and v._entries


def test_an_error_while_refining_keeps_the_list(opened, folders, monkeypatch):
    a, b = folders
    _book(b / "same.xlsx", "Bonn")

    def boom(*_a, **_k):
        raise MemoryError
    monkeypatch.setattr(workers, "refine_modified", boom)
    v = _scan(opened, a, b)
    assert _states(v)["same.xlsx"] == "modified" and _items(v)[1] == "메모리가 부족합니다."


def test_folder_path_box(opened, boxes, folders, tmp_path):
    a, b = folders
    v = _scan(opened, a, b)
    message = v.status.currentMessage()
    for path, part in ((tmp_path / "gone", "폴더를 찾을 수 없습니다."), (a / "same.xlsx", "폴더가 아닌 파일입니다.")):
        v.path_b.setText(str(path))
        v._on_path_entered("b", v.path_b)
        kind, title, text = boxes.pop()
        assert (kind, title) == ("warning", "알림") and part in text and str(path) in text
    assert v.status.currentMessage() == message and v._root_b == str(b)


def test_folder_merge_lists_reasons_in_words(tmp_path):
    src, dst = _book(tmp_path / "s.xlsx", "Köln"), _book(tmp_path / "d.xlsx", "Bonn")
    os.chmod(dst, stat.S_IREAD)
    pairs = [(src, dst, "d.xlsx"), (str(tmp_path / "gone.xlsx"), str(tmp_path / "new.xlsx"), "new.xlsx")]
    try:
        done, fails, _merged = workers.copy_pairs(pairs)
    finally:
        os.chmod(dst, stat.S_IWRITE)
    assert done == 0 and fails == ["d.xlsx: 읽기 전용 파일입니다.", "new.xlsx: 파일을 찾을 수 없습니다."]


def test_folder_merge_names_what_is_in_the_way(tmp_path):
    src = _book(tmp_path / "s.xlsx", "Köln")
    (tmp_path / "d.xlsx").mkdir()
    _write(tmp_path / "sub", b"x")
    done, fails, _merged = workers.copy_pairs([(src, str(tmp_path / "d.xlsx"), "d.xlsx"),
                                              (src, str(tmp_path / "sub" / "e.xlsx"), "sub/e.xlsx")])
    assert done == 0 and fails == ["d.xlsx: 같은 이름의 폴더가 있습니다.",
                                   "sub/e.xlsx: 폴더를 만들 자리에 같은 이름의 파일이 있습니다."]


# ── 5) 명령줄 ────────────────────────────────────────────────────────────────

@pytest.mark.parametrize("args,line", [
    (["a.xlsx", "gone.xlsx"], "B 파일을 불러오지 못했습니다: gone.xlsx"),
    (["gone.xlsx"], "A 파일을 불러오지 못했습니다: gone.xlsx"),
    (["2025", "gone"], "폴더를 불러오지 못했습니다: gone"),
    (["2025", "a.xlsx"], "폴더를 불러오지 못했습니다: a.xlsx"),
])
def test_command_line_reports_what_is_missing(qapp, boxes, tmp_path, monkeypatch, args, line):
    import excel_diff_merge
    from excelmerge.main_window import MainWindow
    monkeypatch.setattr(prefs, "_transient_roots", lambda: ())    # 시험 폴더는 임시 폴더라 원래 남지 않는다
    _book(tmp_path / "a.xlsx", "Köln")
    (tmp_path / "2025").mkdir()
    win = MainWindow()
    try:
        excel_diff_merge._apply_command_line(win, [str(tmp_path / x) for x in args])
        _settle(win)
        assert win.status.currentMessage().split("  | ")[0] == line
        # 없는 경로와, 폴더 비교에 넘어온 파일은 최근 경로에 남기지 않는다
        kept = [os.path.basename(p) for side in "ab" for p in prefs.load_path_history(side)]
        assert kept == [x for x in args[:1] if x != "gone.xlsx"]
    finally:
        win.close()
        win.deleteLater()
        qapp.processEvents()
