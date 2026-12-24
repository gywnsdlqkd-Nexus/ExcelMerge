"""공용 문자열 상수 + 앱 데이터 경로 — 흩어져 있던 값들의 단일 출처.

값은 기존 리터럴과 100% 동일하게 유지한다(diff_matrix 직렬화·기존 비교·테스트 호환).
오타(예: "a_to_b" vs "a2b")로 인한 불일치 버그를 막고 의미를 명시하기 위한 상수화.
"""
import os

# 앱 데이터 디렉터리 이름 — %APPDATA%/<이 이름>/ 아래에 로그·설정을 둔다.
APP_DIR_NAME = "ExcelMerge"


def appdata_path(*parts: str) -> str:
    """%APPDATA%/ExcelMerge/<parts...> 경로. APPDATA 없으면 홈 디렉터리 기준.

    crashlog/logutil/prefs/updater 가 각자 동일 구현을 갖고 있던 것을 통합했다.
    호출 시점에 환경변수를 읽으므로 테스트가 APPDATA 를 임시 폴더로 바꿔치기하는
    방식(_with_tmp_appdata)이 그대로 동작한다 — import 시점에 고정하면 안 된다.
    """
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    return os.path.join(base, APP_DIR_NAME, *parts)


# 크로스포맷 bool 표기 — 같은 논리값이 포맷마다 다르게 찍혀 '거짓 차이'로 잡히던 것을
# 하나로 고정한다. json/uasset 관례인 **소문자**를 정본으로 삼는다(3개 포맷 중 2개가 이미
# 소문자였고, xlsx 만 파이썬 str(bool) 의 "True"/"False" 를 써서 유일한 이탈자였다).
BOOL_TRUE = "true"
BOOL_FALSE = "false"


def bool_to_str(v) -> str:
    """bool → 셀 표시/비교용 정본 문자열. 모든 로더가 이 함수만 쓴다."""
    return BOOL_TRUE if v else BOOL_FALSE


class ErrorText(str):
    """Excel 오류 칸(#N/A · #REF! …)의 글자. 비교와 표시는 보통 글자와 같고, 글자 칸에 적힌 '#N/A' 와 구분할
    때만 쓴다 — 행을 맞추는 키나 열 이름이 될 수 없고, 저장할 때 오류 칸으로 쓴다."""
    __slots__ = ()


# 값의 종류 이름 — 화면의 글자는 같고 종류만 다른 셀을 알릴 때 쓴다(value_notes). JSON 만 쓰는 이름은 아래 줄.
KIND_TEXT, KIND_NUMBER, KIND_BOOL, KIND_DATE, KIND_ERROR = "텍스트", "숫자", "참/거짓", "날짜", "오류 값"
KIND_NULL, KIND_OBJECT, KIND_ARRAY = "null", "객체", "배열"

# diff 셀 상태 — compute_diff가 diff_matrix 각 셀 튜플의 첫 요소로 채운다.
STATUS_SAME = "same"
STATUS_ADDED = "added"
STATUS_MODIFIED = "modified"

# 병합 방향 — staged 값 / 저장·복사 방향.
DIR_A2B = "a_to_b"
DIR_B2A = "b_to_a"

# DiffTableModel 표시 모드.
MODE_EMPTY = "empty"
MODE_DIFF = "diff"
MODE_PREVIEW = "preview"
