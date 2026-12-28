# -*- coding: utf-8 -*-
"""v240 — 값 외 차이의 화면: 상태바 · 셀 색 · 툴팁 · 이동 · '변경점만 보기' (2파일 · 3파일). 합성 데이터만 쓴다."""
import os
import threading
import time

import pytest
from PyQt5.QtCore import Qt
from PyQt5.QtGui import QFont, QFontDatabase
from PyQt5.QtWidgets import QApplication, QLabel

from excelmerge import value_notes as vn
from excelmerge.constants import DIR_A2B
from excelmerge.theme import DIFF_COLORS
from test_v240_nav import _key, _pick, _wait, win  # noqa: F401  win 은 fixture
from test_v240_notes import CODE, F, _book, _project

HEAD = ["Zimmer", "Preis", "Brutto"]
TIP = "수식이 다릅니다. 값이 같아 병합 대상이 아닙니다."


def _rooms(tax="*2", rows=12, **prices):
    """객실 표 — 3열은 수식이고 저장된 결과는 tax 와 관계없이 같다."""
    return [HEAD] + [["Z%d" % i, prices.get("Z%d" % i, 100 + i), F("B%d%s" % (i + 1, tax), (100 + i) * 2)]
                     for i in range(1, rows)]


def _mixed(marks, tax="+B{r}", **prices):
    """marks 행의 수식만 다르게 적은 표."""
    out = _rooms(**prices)
    for r in marks:
        out[r][2] = F("B%d%s" % (r + 1, tax.format(r=r + 1)), out[r][2].value)
    return out


def _parts(v):
    return v.status.currentMessage().split("  | ")


def _ready(v):
    """비교와 그 뒤의 확인까지 끝났다."""
    return lambda: v.status.currentMessage().startswith("비교 완료") and v._notes is not None and v._notes_worker is None


def _open2(win, tmp_path, a, b):  # noqa: F811
    books = [s if isinstance(s, dict) else {"Plan": s} for s in (a, b)]
    v = win.open_file_compare(*(_book(str(tmp_path / n), s) for n, s in zip(("a.xlsx", "b.xlsx"), books)))
    assert _wait(_ready(v))
    return v


def _open3(win, tmp_path, *sheets):  # noqa: F811
    v = win.open_merge3(*(_book(str(tmp_path / n), {"Plan": s}) for n, s in zip(("l.xlsx", "m.xlsx", "r.xlsx"), sheets)))
    assert _wait(_ready(v))
    return v


def _shown(v):
    """필터에 남은 데이터 행 — 모든 패널이 같아야 한다."""
    n = len(v._nav_data()[0])
    found = {tuple(r for r in range(v._key_row + 1, n) if not t.isRowHidden(r)) for t in v._nav_tables()}
    assert len(found) == 1
    return list(found.pop())


def _look(v, r, c, table=0):
    m = v._nav_tables()[table].model()
    return m.data(m.index(r, c), Qt.BackgroundRole), m.data(m.index(r, c), Qt.ToolTipRole)


def _stage(v, cells, direction=DIR_A2B):
    _pick(v._nav_tables()[0], cells)
    v._stage_selected(direction)


NOTED, SAME, MERGED = (DIFF_COLORS[k] for k in ("noted", "same", "merged"))


# ── 2파일 ────────────────────────────────────────────────────────────────────

def test_only_formulas_differ(win, tmp_path):  # noqa: F811
    v = _open2(win, tmp_path, _rooms(), _mixed((3, 4, 9)))
    assert _parts(v) == ["비교 완료: 변경된 셀 없음", "값 외 차이: 수식 3개", "12행 × 3열"]
    assert not any(v._change_counts()) and v.panel_a.table.model().cell_kind(3, 2) == "same"
    for t in (0, 1):
        assert _look(v, 3, 2, t) == (NOTED, TIP + "\nA: =B4*2\nB: =B4+B4")
        assert _look(v, 5, 2, t) == (SAME, None)
    assert _shown(v) == [3, 4, 9], "변경이 없으면 '변경점만 보기' 가 값 외 차이 행을 보인다"
    assert _key(v, "Alt+Down") == "값 외 차이 1/2: 수식  | A: =B4*2  | B: =B4+B4", "이어진 셀은 한 번만 멈춘다"
    assert _key(v, "Alt+Down").startswith("값 외 차이 2/2: 수식  | A: =B10*2")
    assert _key(v, "Alt+Down") == "마지막 값 외 차이입니다."
    assert _key(v, "Alt+Up").startswith("값 외 차이 1/2") and _key(v, "Alt+Up") == "첫 값 외 차이입니다."
    v.diff_only_btn.setChecked(False)
    assert _shown(v) == list(range(1, 12))
    v.diff_only_btn.setChecked(True)
    assert _shown(v) == [3, 4, 9]


def test_nothing_differs(win, tmp_path):  # noqa: F811
    v = _open2(win, tmp_path, _rooms(), {"Plan": _rooms(), "Extra": [["x"]]})
    assert _parts(v) == ["비교 완료: 변경된 셀 없음", "12행 × 3열"] and _shown(v) == []
    assert _key(v, "Alt+Down").startswith("변경된 셀이 없습니다.")


def test_sheets_with_changes_move_and_filter_as_before(win, tmp_path):  # noqa: F811
    v = _open2(win, tmp_path, _rooms(), _mixed((3, 9), Z6=5))
    assert _parts(v)[:2] == ["비교 완료: 수정된 셀 1개", "값 외 차이: 수식 2개"]
    assert _shown(v) == [6] and _look(v, 3, 2)[0] == NOTED
    assert _key(v, "Alt+Down") == "변경 1/1" and _key(v, "Alt+Down") == "마지막 변경 셀입니다."
    v._on_columns_exclude_set([1], True)           # 하나 있던 변경을 비교에서 뺐다
    assert _parts(v) == ["비교 제외 열: B", "변경된 셀 없음"] and _shown(v) == [3, 9]
    assert _key(v, "Alt+Down").startswith("값 외 차이 2/2"), "서 있던 6행에서 이어 간다"
    v._on_columns_exclude_set([1], False)
    assert _shown(v) == [6] and _key(v, "Alt+Up") == "변경 1/1"


def test_excluded_columns_are_not_noted(win, tmp_path):  # noqa: F811
    v = _open2(win, tmp_path, _rooms(), _mixed((3, 9)))
    v._on_columns_exclude_set([2], True)
    assert v._value_note == "" and _shown(v) == [] and _look(v, 3, 2)[1] is None
    assert _key(v, "Alt+Down").startswith("변경된 셀이 없습니다.")
    v._on_columns_exclude_set([2], False)
    assert v._value_note == "  | 값 외 차이: 수식 2개" and _look(v, 3, 2)[0] == NOTED
    v._on_columns_exclude_set([2], True)
    v._run_refresh()                               # 기억해 둔 제외 열로 다시 열린다
    assert _wait(_ready(v)) and _parts(v) == ["비교 완료: 변경된 셀 없음", "비교 제외 열: C", "12행 × 3열"]


def test_kinds_and_row_order(win, tmp_path):  # noqa: F811
    a = _rooms()
    b = _rooms()
    b[2][1] = "102"
    b[4], b[5] = b[5], b[4]
    for r in (4, 5):
        b[r][2] = F("B%d*2" % (r + 1), b[r][2].value)
    v = _open2(win, tmp_path, a, b)
    assert _parts(v)[1] == "값 외 차이: 값 종류 1개 · 행 순서 1개"
    assert _look(v, 2, 1)[1] == "값 종류가 다릅니다. 값이 같아 병합 대상이 아닙니다.\nA: 숫자\nB: 텍스트"
    assert _key(v, "Alt+Down") == "값 외 차이 1/1: 값 종류  | A: 숫자  | B: 텍스트"
    v._on_key_col_changed(-1)                      # 행 순서로 비교하면 순서가 바뀐 행은 변경이다
    assert _wait(lambda: v._notes is not None) and _parts(v)[2] == "값 외 차이: 값 종류 1개"


def test_a_saved_merge_leaves_nothing_to_do(win, tmp_path):  # noqa: F811
    """값을 병합한 셀은 한쪽만 수식으로 남는다 — 병합을 마친 셀이므로 이동 · 필터 · 개수에 다시 나오지 않는다."""
    b = _rooms()
    for r in range(1, 12, 2):
        b[r][2] = 7
    v = _open2(win, tmp_path, _rooms(), b)
    cells = [(r, 2) for r in range(1, 12, 2)]
    assert _shown(v) == [r for r, _c in cells]
    _stage(v, cells)
    v._save_staged("b")
    assert _wait(lambda: v._merged_cells and _ready(v)(), 60)
    assert _parts(v)[0] == "비교 완료: 변경된 셀 없음" and not [p for p in _parts(v) if p.startswith("값 외")]
    assert _shown(v) == [r for r, _c in cells], "병합한 행은 결과를 볼 수 있게 남는다"
    assert _look(v, 1, 2) == (MERGED, None)
    assert _key(v, "Alt+Down").startswith("변경된 셀이 없습니다.")
    v._run_refresh()
    assert _wait(_ready(v)) and _parts(v)[1] == "값 외 차이: 수식 6개", "새로 비교하면 파일에 있는 그대로 알린다"


def test_saving_does_not_flash_noted_rows(win, tmp_path, monkeypatch):  # noqa: F811
    """마지막 변경을 저장한 순간 옛 결과로 값 외 차이 행을 보였다가 다시 읽으며 숨기지 않는다."""
    v = _open2(win, tmp_path, _rooms(), _mixed((3, 9), Z6=5))
    seen = []
    monkeypatch.setattr(v, "_reload_after_save", lambda *_: seen.append((_shown(v), v._value_note)))
    _stage(v, [(6, 1)])
    v._save_staged("b")
    assert _wait(lambda: seen, 60) and seen == [([6], "")]


def test_a_json_pair(win, tmp_path):  # noqa: F811
    for n, price in (("a", "1200"), ("b", '"1200"')):
        (tmp_path / f"{n}.json").write_text('[{"id": 1, "yen": %s}, {"id": 2, "yen": 5}]' % price, encoding="utf-8")
    v = win.open_file_compare(str(tmp_path / "a.json"), str(tmp_path / "b.json"))
    assert _wait(_ready(v)) and _parts(v)[1] == "값 외 차이: 값 종류 1개"
    assert _key(v, "Alt+Down") == "값 외 차이 1/1: 값 종류  | A: 숫자  | B: 텍스트"


def test_large_sheets_say_they_were_not_checked(win, tmp_path, monkeypatch):  # noqa: F811
    monkeypatch.setattr(vn, "MAX_FORMULAS", 3)
    a = _rooms()
    v = _open2(win, tmp_path, a, [a[0], a[2], a[1], *_mixed((4,))[3:]])
    assert _parts(v)[1:3] == ["시트가 커서 수식과 값 종류는 확인하지 않음", "값 외 차이: 행 순서 1개"]


# ── 확인하는 동안 ────────────────────────────────────────────────────────────

@pytest.fixture
def held(monkeypatch):
    """확인을 붙잡아 둔다 — set() 하면 진행하고, 그만두라는 요청이 오면 바로 그만둔다."""
    go, real = threading.Event(), vn.check
    go.stopped = 0                                 # 그만둔 확인의 수 — 끝난 스레드에는 요청이 있었는지 물을 수 없다

    def check(*args):
        while not go.wait(0.005):
            if args[-1]():
                go.stopped += 1
                raise vn.Stopped
        return real(*args)
    monkeypatch.setattr(vn, "check", check)
    yield go
    go.set()


def _compared(v):
    return lambda: v.status.currentMessage().startswith("비교 완료") and v._notes_worker is not None


def _start2(win, tmp_path, a, b):  # noqa: F811
    v = win.open_file_compare(_book(str(tmp_path / "a.xlsx"), a), _book(str(tmp_path / "b.xlsx"), b))
    assert _wait(_compared(v))
    return v


def test_late_notes_do_not_cover_another_message(win, tmp_path, held):  # noqa: F811
    v = _start2(win, tmp_path, {"Plan": _rooms()}, {"Plan": _mixed((3,), Z6=5)})
    assert _parts(v)[:2] == ["비교 완료: 수정된 셀 1개", "12행 × 3열"], "확인을 기다리지 않고 결과를 보인다"
    assert _key(v, "Alt+Down") == "변경 1/1"
    held.set()
    assert _wait(lambda: v._notes is not None)
    assert v.status.currentMessage() == "변경 1/1" and _look(v, 3, 2)[0] == NOTED


def test_a_file_changed_meanwhile_gives_no_notes(win, tmp_path, held):  # noqa: F811
    v = _start2(win, tmp_path, {"Plan": _rooms()}, {"Plan": _mixed((3,))})
    os.utime(tmp_path / "b.xlsx", (1, 1))
    held.set()
    assert _wait(lambda: v._notes_worker is None) and v._notes is None and v._value_note == ""


def test_another_file_or_a_failure_drops_the_notes(win, tmp_path, held):  # noqa: F811
    v = _start2(win, tmp_path, {"Plan": _rooms()}, {"Plan": _mixed((3,))})
    v.load_pair(str(tmp_path / "a.xlsx"), _book(str(tmp_path / "c.xlsx"), {"Plan": _rooms()}))
    assert v._notes_worker is None and _wait(lambda: held.stopped == 1)
    held.set()
    assert _wait(_ready(v)) and _parts(v) == ["비교 완료: 변경된 셀 없음", "12행 × 3열"]

    v.load_pair(str(tmp_path / "a.xlsx"), str(tmp_path / "b.xlsx"))
    assert _wait(_ready(v)) and _look(v, 3, 2)[0] == NOTED
    (tmp_path / "bad.xlsx").write_bytes(b"")
    v.load_pair(str(tmp_path / "a.xlsx"), str(tmp_path / "bad.xlsx"))
    assert _wait(lambda: "불러오지 못했습니다" in v.status.currentMessage())
    assert (v._notes, v._value_note, v._shown_notes) == (None, "", {})
    assert not v.panel_a.table.model()._noted


def test_closing_the_tab_does_not_wait_for_the_check(win, tmp_path, held):  # noqa: F811
    v = _start2(win, tmp_path, {"Plan": _rooms()}, {"Plan": _mixed((3,))})
    t0 = time.perf_counter()
    win._close_tab(win.tabs.indexOf(v))
    assert time.perf_counter() - t0 < 2


def test_sheets_left_with_staged_cells_come_back_with_their_notes(win, tmp_path, held):  # noqa: F811
    a, b = {"Plan": _rooms(), "Other": _rooms()}, {"Plan": _mixed((3,), Z6=5), "Other": _rooms("+0", 3)}
    v = _start2(win, tmp_path, a, b)
    _stage(v, [(6, 1)])
    v.sheet_tabs.setCurrentIndex(1)                # 확인하기 전에 떠난다
    assert _wait(_compared(v))
    v.sheet_tabs.setCurrentIndex(0)
    held.set()
    assert _wait(_ready(v)) and "값 외 차이: 수식 1개" in _parts(v) and _look(v, 3, 2)[0] == NOTED
    v.sheet_tabs.setCurrentIndex(1)
    assert _wait(_ready(v))
    v.sheet_tabs.setCurrentIndex(0)                # 이번에는 확인한 것을 그대로 되살린다
    assert v._notes_worker is None and "값 외 차이: 수식 1개" in _parts(v) and _look(v, 3, 2)[0] == NOTED


# ── 3파일 ────────────────────────────────────────────────────────────────────

def test_three_files(win, tmp_path):  # noqa: F811
    left = _mixed((3,))
    left[7], left[8] = left[8], left[7]
    for r in (7, 8):
        left[r][2] = F("B%d*2" % (r + 1), left[r][2].value)
    v = _open3(win, tmp_path, left, _rooms(), _mixed((3, 9), "*(1+1)"))
    assert _parts(v)[0] == "비교 완료: 변경된 셀 없음"
    assert "값 외 차이: 수식 2개 · 행 순서(왼쪽 1개)" in _parts(v)
    assert _shown(v) == [3, 9] and v._moved == (1, 0)
    for t in (0, 1, 2):
        assert _look(v, 3, 2, t) == (NOTED, TIP + "\n왼쪽: =B4+B4\n가운데: =B4*2\n오른쪽: =B4*(1+1)")
    assert _key(v, "Alt+Down") == "값 외 차이 1/2: 수식  | 왼쪽: =B4+B4  | 가운데: =B4*2  | 오른쪽: =B4*(1+1)"
    assert _key(v, "Alt+Shift+Down") == "미해결 충돌이 없습니다."
    v._on_columns_exclude_set([2], True)
    assert _shown(v) == [] and v._value_note == "  | 값 외 차이: 행 순서(왼쪽 1개)"


def test_three_files_with_changes(win, tmp_path):  # noqa: F811
    v = _open3(win, tmp_path, _mixed((3,), Z6=5), _rooms(), _rooms())
    assert _parts(v)[0] == "비교 완료: 수정된 셀 1개" and "값 외 차이: 수식 1개" in _parts(v)
    assert _shown(v) == [6] and _key(v, "Alt+Down") == "변경 1/1" and _look(v, 3, 2)[0] == NOTED
    v._on_key_col_changed(1)
    assert v._notes is None and v._value_note == ""
    assert _wait(lambda: v._notes is not None) and not v._computing


def test_three_files_changed_while_checking(win, tmp_path, held):  # noqa: F811
    v = win.open_merge3(*(_book(str(tmp_path / n), {"Plan": s, "Other": s}) for n, s in (
        ("l.xlsx", _mixed((3,), Z6=5)), ("m.xlsx", _rooms()), ("r.xlsx", _rooms()))))
    assert _wait(_compared(v))
    _stage(v, [(6, 1)], "l>b")
    v.sheet_tabs.setCurrentIndex(1)
    assert _wait(lambda: held.stopped == 1) and _wait(_compared(v))
    v.sheet_tabs.setCurrentIndex(0)
    held.set()
    assert _wait(_ready(v)) and "값 외 차이: 수식 1개" in _parts(v)
    old_note = v._value_note
    v._start_session()
    assert old_note and v._value_note == "" and v._notes is None
    QApplication.processEvents()
    assert _wait(_ready(v))


# ── 매크로 ───────────────────────────────────────────────────────────────────

def _macro_books(tmp_path, *codes):
    return [_book(str(tmp_path / ("%d.xlsm" % i)), {"Plan": _rooms()}, _project({"Module1": c}, cache=b"\x01\x16%c" % (3 + i)))
            for i, c in enumerate(codes)]


def test_macros(win, tmp_path):  # noqa: F811
    v = win.open_file_compare(*_macro_books(tmp_path, CODE, CODE.replace("Fertig", "Bereit")))
    assert _wait(_ready(v)) and _parts(v) == ["비교 완료: 변경된 셀 없음", "값 외 차이: 매크로", "12행 × 3열"]
    assert _shown(v) == [] and _key(v, "Alt+Down").startswith("변경된 셀이 없습니다."), "갈 셀은 없다"


def test_macros_saved_again_are_the_same(win, tmp_path):  # noqa: F811
    v = win.open_file_compare(*_macro_books(tmp_path, CODE, CODE))
    assert _wait(_ready(v)) and _parts(v) == ["비교 완료: 변경된 셀 없음", "12행 × 3열"]


def test_macros_in_three_files(win, tmp_path):  # noqa: F811
    v = win.open_merge3(*_macro_books(tmp_path, CODE.replace("Fertig", "Bereit"), CODE, CODE))
    assert _wait(_ready(v)) and "값 외 차이: 매크로(왼쪽)" in _parts(v)


@pytest.fixture
def screen_fonts():
    """화면 없이 도는 Qt 에는 글꼴이 없어 글자 폭이 실제와 다르다."""
    ids = [QFontDatabase.addApplicationFont("C:/Windows/Fonts/" + n) for n in ("malgun.ttf", "malgunbd.ttf", "seguiemj.ttf")]
    if -1 in ids:
        pytest.skip("맑은 고딕이 없다")
    yield
    for i in ids:
        QFontDatabase.removeApplicationFont(i)
    # 앱 글꼴은 지운 글꼴로 만든 크기를 계속 들고 있다 — 새로 만들어 주지 않으면 뒤 시험의 표마다 행 높이가 22 → 28 이 된다
    font = QFont()
    font.fromString(QApplication.font().toString())
    QApplication.setFont(font)


def test_windows_fit_a_1280_wide_screen(screen_fonts, win, tmp_path):  # noqa: F811
    """범례가 늘어도 논리 폭 1280 화면에 창이 들어간다."""
    _open2(win, tmp_path, _rooms(), _mixed((3,)))
    assert win.minimumSizeHint().width() <= 1280
    v = _open3(win, tmp_path, _rooms(), _rooms(), _mixed((3,)))
    assert win.minimumSizeHint().width() <= 1280
    win.resize(1280, 700)
    QApplication.processEvents()
    bar = [w for w in v.findChildren(QLabel) if w.text() in ("값 외 차이", "충돌") and w.isVisible()]
    assert win.width() == 1280 and bar
    assert all(w.width() >= w.sizeHint().width() for w in bar), "범례의 글자가 잘리지 않는다"
