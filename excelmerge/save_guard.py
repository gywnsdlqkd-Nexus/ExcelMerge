# -*- coding: utf-8 -*-
"""저장 전 확인 · 저장 뒤 안내 — 2파일(diff_view)과 3파일(diff3_view)이 같이 쓴다.

· 행 삭제로 수식이 **새로** #REF! 가 되면, 저장 워커는 파일을 쓰지 않고 ref_breaks 를 낸다.
  여기서 사용자에게 묻고, '예' 면 같은 저장을 allow_ref_breaks=True 로 다시 시작한다.
  (워커 스레드는 창을 띄울 수 없다 — 그래서 '멈추고 묻고 다시' 의 순서다. 파일은 그 사이
  한 번도 바뀌지 않는다: 임시 파일에서 멈춘다.)
· 행 삭제에 맞춰 범위를 옮기지 못하는 차트 · 피벗 테이블 원본 · 스파크라인, 배열 수식이 다시 계산해 사라질
  병합 값도 같은 신호(SaveRisks)로 와서 **한 창에** 모아 묻는다.
· 통합문서에 수식이 있으면 저장 완료 안내에 '열 때 다시 계산된다' 를 붙인다(저장이
  workbook.xml 에 fullCalcOnLoad 를 둔다 — 그 전까지 파일의 수식 결과 캐시는 옛 값이다). Excel 이 이미
  수동 계산이면 따르지 않으므로 F9 도 함께 알린다.
· 가져올 칸에 **계산 결과가 저장되지 않은 수식**이 있으면 저장을 시작하기 전에 묻는다(confirm_uncached) —
  값으로 병합하므로 그 칸은 빈 셀이 된다.
"""
from PyQt5.QtWidgets import QMessageBox

from . import cell_scan, merge_notes
from .loaders import uncached_formulas

# Excel 의 계산 방식은 통합문서가 아니라 **Excel 전체**에 걸린다 — 처음 연 통합문서의 방식을 따른다. 수동 계산
# 통합문서(44차에 37개)를 먼저 열어 둔 Excel 에서는 fullCalcOnLoad 를 둔 자동 계산 저장본도 다시 계산되지 않는다
# (숨은 Excel 실측). 그래서 '열 때 다시 계산됩니다' 만 쓰면 사실과 다른 경우가 있다 — 그 경우와 F9 를 함께
# 알린다(검수 보완 2회차 F5).
RECALC_NOTE = ("수식 결과는 Excel에서 파일을 열 때 다시 계산됩니다. "
               "Excel이 수동 계산 모드인 경우 F9 키를 눌러 다시 계산한 후 저장하세요.")
# 수동 계산 통합문서는 Excel 이 fullCalcOnLoad 를 따르지 않는다 — 혼자 열면 수식 결과가 옛 값이다(숨은 Excel 실측,
# 44차 Data_AttendanceReward_CS). 계산 방식은 기획자가 큰 표의 속도를 위해 고른 설정이라 바꾸지 않고 알린다.
# 자동 계산 통합문서가 먼저 열린 Excel 에서는 계산되기도 하므로 '되지 않을 수 있습니다' 로 쓴다.
MANUAL_CALC_NOTE = ("이 통합 문서는 수동 계산 모드로 설정되어 있어 수식 결과가 자동으로 업데이트되지 않을 수 있습니다. "
                    "Excel에서 F9 키를 눌러 다시 계산한 후 저장하세요.")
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


def _examples(names) -> str:
    return ", ".join(names[:_EXAMPLES]) + (" …" if len(names) > _EXAMPLES else "")


def _unmoved_names(unmoved) -> str:
    """'차트 1개, 피벗 테이블 원본 2개' — unmoved = {(종류, 부품, …)}."""
    kinds = [u[0] for u in unmoved]
    return ", ".join(f"{name} {kinds.count(kind):,}개" for kind, name in (
        ("chart", "차트"), ("pivot", "피벗 테이블 원본"), ("sparkline", "스파크라인")) if kind in kinds)


def ref_breaks_text(breaks) -> str:
    """저장 전 질문의 본문 — 해당하는 것만 한 문단씩(breaks = xlsx_writer.SaveRisks)."""
    parts = []
    if breaks:
        parts.append(f"삭제되는 행을 참조하는 수식 {len(breaks)}개에 #REF! 오류가 발생합니다.\n"
                     f"예: {_examples([_example(b) for b in breaks])}\n"
                     "위 수식을 참조하는 다른 수식에도 오류가 발생할 수 있습니다.")
    unmoved, lost = getattr(breaks, "unmoved", ()), getattr(breaks, "lost", ())
    if unmoved:
        parts.append(f"삭제되는 행의 영향을 받는 {_unmoved_names(unmoved)}의 범위는 자동으로 조정되지 않습니다.\n"
                     "저장한 파일에 다른 행의 데이터가 표시될 수 있으므로 Excel에서 범위를 확인하세요.")
    if lost:
        parts.append(f"배열 수식의 결과 셀 {len(lost):,}개는 Excel에서 다시 계산되어 병합한 값이 유지되지 않습니다.\n"
                     f"예: {_examples(lost)}\n"
                     "저장한 후 Excel에서 계산 결과를 확인하세요.")
    blank = getattr(breaks, "blank", ())
    if blank:
        parts.append(f"가져올 수식 {len(blank):,}개는 수식으로 저장할 수 없고 계산 결과도 저장되어 있지 않아 빈 셀이 됩니다.\n"
                     f"예: {_examples(blank)}\n"
                     "값을 가져올 파일을 Excel에서 열어 저장한 후 다시 비교하면 계산 결과를 병합할 수 있습니다.")
    if getattr(breaks, "rest", 0):
        parts.append(f"배열 수식 {breaks.heads:,}개는 첫 셀이 값으로 대체되어 "
                     f"나머지 셀 {breaks.rest:,}개도 더 이상 계산되지 않습니다.")
    if getattr(breaks, "formulas", 0):
        parts.append(formulas_text(breaks.formulas))
    return "\n\n".join([*parts, "계속 저장하시겠습니까?"])


def formulas_text(n: int) -> str:
    return f"수식 {n:,}개가 값으로 대체됩니다."


def ask_ref_breaks(parent, breaks) -> bool:
    other = any(getattr(breaks, name, ()) for name in ("unmoved", "lost", "blank"))
    title = "저장 전 확인" if other else "수식 참조 오류"
    ans = QMessageBox.question(parent, title, ref_breaks_text(breaks),
                               QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
    return ans == QMessageBox.Yes


def unmoved_note(worker) -> str:
    """저장 완료 안내에 붙일 문단 — 범위를 옮기지 못한 차트 등이 있었으면 다시 알린다."""
    try:
        unmoved = getattr(worker, "unmoved", None)
    except RuntimeError:
        unmoved = None
    return (f"\n\n{_unmoved_names(unmoved)}의 범위는 조정되지 않았습니다. Excel에서 범위를 확인하세요."
            if unmoved else "")


def warn_changed_outside(view, path: str, *, source: bool = False):
    """비교한 뒤 외부에서 바뀐 파일이라 저장하지 않았다 — 2파일 · 3파일이 저장을 시작할 때와 쓰는 도중에 같이 쓴다.
    source=True 면 저장할 파일이 아니라 값을 가져올 파일이 바뀌었다."""
    view.status.showMessage("파일이 외부에서 변경되었습니다. 새로고침(F5)하세요.")
    QMessageBox.warning(view, "저장 중단",
                        ("원본 값을 가져올" if source else "저장할")
                        + " 파일이 외부에서 변경되어 저장을 중단했습니다.\n"
                          "새로고침(F5)한 후 다시 병합하세요.\n\n" + path)


def _wait(worker):
    """ref_breaks 는 run() 끝에서 나온다 — 다시 저장하기 전에 그 스레드가 끝나길 기다린다
    (안 기다리면 '저장 중' 으로 보여 다시 저장이 막힌다)."""
    try:
        if worker is not None:
            worker.wait(10000)
    except RuntimeError:
        pass


def uncached_text(cells) -> str:
    """cells = [(셀 이름, 수식 본문)] — 가져올 칸 중 계산 결과가 저장되지 않은 수식."""
    where, body = cells[0]
    more = " …" if len(cells) > 1 else ""
    return (f"가져올 셀 중 수식 {len(cells):,}개에 계산 결과가 저장되어 있지 않습니다. "
            "계속하면 해당 셀은 빈 셀로 저장됩니다.\n"
            f"예: {where} ={body[:80]}{more}\n\n"
            "값을 가져올 파일을 Excel에서 열어 저장한 후 다시 비교하면 계산 결과를 병합할 수 있습니다.\n"
            "빈 셀로 저장하시겠습니까?")


def confirm_uncached(view, cells, note: str = "") -> bool:
    """결과가 없는 수식이 빈 셀로 저장되기 전에 묻는다. 가져올 것 중에 없으면 묻지 않고 True.
    note 는 같은 창에 함께 알릴 문장이다."""
    if not cells:
        return True
    ans = QMessageBox.question(view, "계산 결과가 없는 수식", (note and note + "\n\n") + uncached_text(cells),
                               QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
    if ans == QMessageBox.Yes:
        return True
    view.status.showMessage("저장이 취소되었습니다. 계산 결과가 없는 수식이 포함되어 있습니다.")
    return False


def uncached_sources(sheets, layout, paths: dict) -> list:
    """저장할 준비 전체에서 결과가 없는 수식 → [(셀 이름, 수식 본문)].

    sheets = [(시트, 매트릭스, 행 메타, 열 메타, 준비)], paths = {결정: 값을 가져올 파일}."""
    out = []
    for name, matrix, row_meta, col_meta, decisions in sheets:
        if not decisions:
            continue
        found = {d: uncached_formulas(p, name) for d, p in paths.items() if p}
        out += [(merge_notes.cell_name(name, r, c), cell_scan.formula_text((r, c), found[d][(r, c)]))
                for d, r, c in merge_notes.uncached_cells(matrix, row_meta, col_meta, decisions, layout,
                                                          found)]
    return out


def _declined(breaks) -> str:
    return "저장이 취소되었습니다. " + (
        "수식 참조 오류가 발생하는 행 삭제가 포함되어 있습니다." if breaks else
        "행 삭제에 맞춰 조정되지 않는 범위가 있습니다." if getattr(breaks, "unmoved", ()) else
        "배열 수식의 결과 셀이 포함되어 있습니다." if getattr(breaks, "lost", ()) else
        "계산 결과가 없는 수식이 포함되어 있습니다.")


def on_two_way_ref_breaks(view, side, worker, breaks):
    """2파일 저장이 물을 것(SaveRisks) 때문에 멈췄다 — 저장 상태를 풀고 묻는다."""
    _wait(worker)
    view._save_in_flight = False
    view._saving_staged = view._saving_ctx = view._saving_gen = None
    # 함께 쓰려던 다른 시트들 — 아무것도 쓰지 않았으니 저장 오류 때처럼 비운다(다시 저장하면 새로 모은다)
    view._saving_jobs = []
    view._saving_rebase = []
    view.status.discard_progress(view._save_owner)     # '저장 중...' 도 — 답한 뒤 저장을 시작하지 못할 수 있다
    view._set_buttons_enabled(True)
    if view._closing:                        # 닫는 중 — 물을 화면이 없다. 쓰지 않는다.
        QMessageBox.warning(view, "저장 중단",
                            _declined(breaks) + "\n\n" + ref_breaks_text(breaks).splitlines()[0])
        return
    if ask_ref_breaks(view, breaks):
        view._save_staged(side, allow_ref_breaks=True)
    else:
        view.status.showMessage(_declined(breaks))
    # 저장 중에 미뤄 둔 비교 — '예' 라도 그 사이 경로나 파일이 바뀌었으면 저장은 시작되지 않는다
    if getattr(view, "_compare_after_save", False) and not view._save_in_flight:
        view._run_compare()


def on_three_way_ref_breaks(view, role, worker, breaks):
    """3파일 저장이 물을 것(SaveRisks) 때문에 멈췄다 — 저장 상태를 풀고 묻는다."""
    _wait(worker)
    view._save_in_flight = False
    view.status.discard_progress(view._save_owner)     # '저장 중...' 도 — 답한 뒤 저장을 시작하지 못할 수 있다
    view._set_buttons_enabled(True)
    if view._closing:
        QMessageBox.warning(view, "저장 중단",
                            _declined(breaks) + "\n\n" + ref_breaks_text(breaks).splitlines()[0])
        return
    if ask_ref_breaks(view, breaks):
        # P4V '결과에 빠지는 변경' 질문은 이미 답했다 — 다시 묻지 않는다.
        view._save(role, allow_ref_breaks=True)
    else:
        view.status.showMessage(_declined(breaks))
    # 저장 중에 미뤄 둔 다시 열기 — 2파일과 같다
    if getattr(view, "_session_after_save", False) and not view._save_in_flight:
        view._start_session()
