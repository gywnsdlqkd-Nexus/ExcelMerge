# -*- coding: utf-8 -*-
"""저장하지 않은 병합 준비를 버리기 전에 묻는다 — 2026-12-21 검수(tabs_loading-01 · sheets-01 ·
merge_save-05 · keys_columns-06).

예전엔 탭 닫기 · 창 닫기 · F5 · 같은 탭에 파일 넣기 · 키 변경이 아무것도 묻지 않고 준비를 버렸다.
기본 답은 '아니요' — 실수로 Enter 를 눌러도 준비가 남는다.

호출부는 `confirm.ask_discard(...)` 처럼 **모듈을 거쳐** 부른다(시험이 이 함수 하나로 답을 정한다).
"""
from PyQt5.QtWidgets import QMessageBox


def discard_text(cells: int) -> str:
    return f"저장하지 않은 병합 준비 셀 {cells}개를 취소하고 계속하시겠습니까?"


def unmerged_text(cells: int, closing: bool = False) -> str:
    """저장한 파일에서 병합을 푼 칸이 아직 파일에 반영되지 않았다(검수 보완 2회차 F1)."""
    tail = "저장하지 않고 닫으시겠습니까?" if closing else "저장하지 않고 계속하시겠습니까?"
    return f"{unmerged_line(cells)}\n{tail}"


def unmerged_line(cells: int) -> str:
    return f"셀 {cells}개의 병합 취소가 저장되지 않았습니다."


def kept_text(what: str, cells: int) -> str:
    """'아니요' 를 고른 뒤의 상태바 안내. 묻는 동안 저장이 끝나 남은 준비가 없을 수 있다."""
    return f"{what} 취소됨" + ("(병합 준비 유지)" if cells else "")


P4V_UNSAVED = "병합 결과가 저장되지 않아 병합이 완료되지 않습니다."


def ask_discard(parent, text: str, title: str = "병합 준비 취소") -> bool:
    """예 → True(버리고 계속). 기본 단추는 '아니요'."""
    ans = QMessageBox.question(parent, title, text,
                               QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
    return ans == QMessageBox.Yes
