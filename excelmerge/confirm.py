# -*- coding: utf-8 -*-
"""저장하지 않은 병합 준비를 버리기 전에 묻는다 — 2026-12-21 검수(tabs_loading-01 · sheets-01 ·
merge_save-05 · keys_columns-06).

예전엔 탭 닫기 · 창 닫기 · F5 · 같은 탭에 파일 넣기 · 키 변경이 아무것도 묻지 않고 준비를 버렸다.
기본 답은 '아니요' — 실수로 Enter 를 눌러도 준비가 남는다.

호출부는 `confirm.ask_discard(...)` 처럼 **모듈을 거쳐** 부른다(시험이 이 함수 하나로 답을 정한다).
"""
from PyQt5.QtWidgets import QMessageBox


def discard_text(cells: int) -> str:
    return f"저장하지 않은 병합 준비 {cells}칸이 있습니다.\n버리고 계속할까요?"


def unmerged_text(cells: int, closing: bool = False) -> str:
    """저장한 파일에서 병합을 푼 칸이 아직 파일에 반영되지 않았다(검수 보완 2회차 F1)."""
    tail = "버리고 닫을까요?" if closing else "버리고 계속할까요?"
    return (f"병합을 푼 {cells}칸을 아직 저장하지 않았습니다 — 저장한 파일에는 그 값이 그대로 남습니다.\n"
            + tail)


P4V_UNSAVED = "결과 파일을 아직 저장하지 않았습니다 — 닫으면 P4V 병합이 끝나지 않습니다."


def ask_discard(parent, text: str, title: str = "병합 준비 버리기") -> bool:
    """예 → True(버리고 계속). 기본 단추는 '아니요'."""
    ans = QMessageBox.question(parent, title, text,
                               QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
    return ans == QMessageBox.Yes
