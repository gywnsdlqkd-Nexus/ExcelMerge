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


P4V_UNSAVED = "결과 파일을 아직 저장하지 않았습니다 — 닫으면 P4V 병합이 끝나지 않습니다."


def ask_discard(parent, text: str, title: str = "병합 준비 버리기") -> bool:
    """예 → True(버리고 계속). 기본 단추는 '아니요'."""
    ans = QMessageBox.question(parent, title, text,
                               QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
    return ans == QMessageBox.Yes
