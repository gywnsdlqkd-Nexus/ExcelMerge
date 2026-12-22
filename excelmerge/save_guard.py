# -*- coding: utf-8 -*-
"""저장 전 확인 · 저장 뒤 안내 — 2파일(diff_view)과 3파일(diff3_view)이 같이 쓴다.

· 행 삭제로 수식이 **새로** #REF! 가 되면, 저장 워커는 파일을 쓰지 않고 ref_breaks 를 낸다.
  여기서 사용자에게 묻고, '예' 면 같은 저장을 allow_ref_breaks=True 로 다시 시작한다.
  (워커 스레드는 창을 띄울 수 없다 — 그래서 '멈추고 묻고 다시' 의 순서다. 파일은 그 사이
  한 번도 바뀌지 않는다: 임시 파일에서 멈춘다.)
· 통합문서에 수식이 있으면 저장 완료 안내에 '열 때 다시 계산된다' 를 붙인다(저장이
  workbook.xml 에 fullCalcOnLoad 를 둔다 — 그 전까지 파일의 수식 결과 캐시는 옛 값이다). Excel 이 이미
  수동 계산이면 따르지 않으므로 F9 도 함께 알린다.
"""
from PyQt5.QtWidgets import QMessageBox

from .merge_notes import duplicates_text

# Excel 의 계산 방식은 통합문서가 아니라 **Excel 전체**에 걸린다 — 처음 연 통합문서의 방식을 따른다. 수동 계산
# 통합문서(44차에 37개)를 먼저 열어 둔 Excel 에서는 fullCalcOnLoad 를 둔 자동 계산 저장본도 다시 계산되지 않는다
# (숨은 Excel 실측). 그래서 '열 때 다시 계산됩니다' 만 쓰면 사실과 다른 경우가 있다 — 그 경우와 F9 를 함께
# 알린다(검수 보완 2회차 F5).
RECALC_NOTE = ("수식 칸은 Excel 에서 열 때 다시 계산됩니다. 단, 수동 계산 통합문서가 이미 열려 있는 Excel 에서 "
               "열면 다시 계산되지 않으니 F9(모두 계산)를 누른 뒤 저장하세요.")
# 수동 계산 통합문서는 Excel 이 fullCalcOnLoad 를 따르지 않는다 — 혼자 열면 수식 결과가 옛 값이다(숨은 Excel 실측,
# 44차 Data_AttendanceReward_CS). 계산 방식은 기획자가 큰 표의 속도를 위해 고른 설정이라 바꾸지 않고 알린다.
# 자동 계산 통합문서가 먼저 열린 Excel 에서는 계산되기도 하므로 '되지 않을 수 있습니다' 로 쓴다.
MANUAL_CALC_NOTE = ("이 통합문서는 수동 계산이라 Excel 에서 열어도 수식 칸이 다시 계산되지 않을 수 있습니다 — "
                    "Excel 에서 F9(모두 계산)를 누른 뒤 저장해야 수식 결과가 맞습니다. "
                    "그 전에 데이터 변환기를 돌리면 옛 값이 들어갑니다.")
_EXAMPLES = 3


def recalc_note(worker) -> str:
    """저장을 마친 워커가 '수식이 있는 통합문서' 를 썼으면 안내 한 줄(앞에 빈 줄), 아니면 ''."""
    try:
        if not getattr(worker, "recalc", False):
            return ""
        return "\n\n" + (MANUAL_CALC_NOTE if getattr(worker, "manual_calc", False) else RECALC_NOTE)
    except RuntimeError:                     # 워커 C++ 객체가 이미 지워졌다
        return ""


def _example(b) -> str:
    where = b.get("cell") or ""
    if b.get("sheet") and not where.startswith("이름 "):
        where = f"{b['sheet']}!{where}"
    return f"{where} {b.get('formula') or ''}".strip()


def ref_breaks_text(breaks) -> str:
    ex = ", ".join(_example(b) for b in breaks[:_EXAMPLES])
    more = " …" if len(breaks) > _EXAMPLES else ""
    return (f"행 삭제로 수식 {len(breaks)}개가 #REF! 가 됩니다(예: {ex}{more}).\n"
            "그 칸을 가리키는 다른 수식(예: 아래로 이어지는 ID =윗칸+1)도 Excel 에서 다시 계산하면 "
            "연쇄로 #REF! 가 됩니다.\n"
            "그래도 저장할까요?")


def ask_ref_breaks(parent, breaks) -> bool:
    ans = QMessageBox.question(parent, "수식이 깨집니다", ref_breaks_text(breaks),
                               QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
    return ans == QMessageBox.Yes


def ask_duplicates(parent, found) -> bool:
    """found = [(시트, [Duplicate])] — 비어 있으면 묻지 않고 True. 저장 워커를 띄우기 전에 부른다."""
    found = [(sheet, dups) for sheet, dups in found if dups]
    if not found:
        return True
    ans = QMessageBox.question(parent, "겹치는 ID 가 생깁니다", duplicates_text(found),
                               QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
    return ans == QMessageBox.Yes


def _wait(worker):
    """ref_breaks 는 run() 끝에서 나온다 — 다시 저장하기 전에 그 스레드가 끝나길 기다린다
    (안 기다리면 '저장 중' 으로 보여 다시 저장이 막힌다)."""
    try:
        if worker is not None:
            worker.wait(10000)
    except RuntimeError:
        pass


_DECLINED = "저장하지 않음 — 행 삭제로 수식이 #REF! 가 되는 저장을 취소했습니다."


def on_two_way_ref_breaks(view, side, worker, breaks):
    """2파일 저장이 #REF! 때문에 멈췄다 — 저장 상태를 풀고 묻는다."""
    _wait(worker)
    view._save_in_flight = False
    view._saving_staged = view._saving_ctx = view._saving_gen = None
    # 함께 쓰려던 다른 시트들 — 아무것도 쓰지 않았으니 저장 오류 때처럼 비운다(다시 저장하면 새로 모은다)
    view._saving_jobs = []
    view._saving_rebase = []
    view.status.end_progress(owner=view._save_owner)
    view._set_buttons_enabled(True)
    if view._closing:                        # 닫는 중 — 물을 화면이 없다. 쓰지 않는다.
        QMessageBox.warning(view, "저장하지 않음",
                            _DECLINED + "\n\n" + ref_breaks_text(breaks).splitlines()[0])
        return
    if ask_ref_breaks(view, breaks):
        view._save_staged(side, allow_ref_breaks=True)
        return
    view.status.showMessage(_DECLINED)
    if getattr(view, "_compare_after_save", False):
        view._run_compare()                  # 저장 중에 미뤄 둔 비교


def on_three_way_ref_breaks(view, role, worker, breaks):
    """3파일 저장이 #REF! 때문에 멈췄다 — 저장 상태를 풀고 묻는다."""
    _wait(worker)
    view._save_in_flight = False
    view.status.end_progress(owner=view._save_owner)
    view._set_buttons_enabled(True)
    if view._closing:
        QMessageBox.warning(view, "저장하지 않음",
                            _DECLINED + "\n\n" + ref_breaks_text(breaks).splitlines()[0])
        return
    if ask_ref_breaks(view, breaks):
        # P4V '결과에 빠지는 변경' 질문은 이미 답했다 — 다시 묻지 않는다.
        view._save(role, allow_ref_breaks=True)
        return
    view.status.showMessage(_DECLINED)
    if getattr(view, "_session_after_save", False):
        view._start_session()                # 저장 중에 미뤄 둔 다시 열기
