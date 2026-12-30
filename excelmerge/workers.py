"""백그라운드 QThread 워커 (excel_diff_merge.py에서 분리)."""
import os
import shutil
import threading
import time
from collections import namedtuple

from PyQt5.QtCore import QThread, pyqtSignal

from .loaders import (
    align_tables, array_ranges, load_values_any, load_formula_flags_any, uncached_formulas,
)
from .diff_engine import (
    compute_diff, count_changed_masked, count_dropped_key_rows, keep_mask,
    row_change_masks,
)
from .folder_compare import compare_folders, pair_differences, refine_modified
from . import formula_merge, merge_notes, native_read
from .value_notes import Stopped, taking_turns
from .file_replace import changed_by, changed_file, copy_over, replace_file, temp_beside
from .xlsx_writer import (RefBreaksError, SaveRisks, _is_file_locked, _promote_empty_cols_to_delete,
                          _write_patches_to_file)
from . import file_errors, native
from .logutil import log
from .merge_build import build_side_patches, deleted_rows, expand_whole_rows, new_row_blanks
from .constants import DIR_A2B, DIR_B2A

# 한 시트에 쓸 것(StagedMergeWorker._plan_sheet). slots · formulas 는 '수식 포함' 저장에서만 있다
_Plan = namedtuple("_Plan", "path sheet patches inserts deletes del_cols style_src n_cells scope slots formulas",
                   defaults=(None, None))
_PROGRESS_INTERVAL = 0.1   # 진행률 emit 최소 간격 (초) — 상태바 스팸 방지


def _fmt_progress(done: int, total) -> str:
    if total:
        return f"{done:,}/{total:,}행"
    return f"{done:,}행"


class PreviewWorker(QThread):
    """단일 파일의 '값'만 로드해 미리보기 데이터를 돌려준다(빠른 경로)."""
    done = pyqtSignal(str, object)   # side('a'|'b'), 읽기 전용 값 캐시 참조
    error = pyqtSignal(object)
    progress = pyqtSignal(str)         # 로딩 진행률 상태바 메시지
    progress_n = pyqtSignal(int, int)  # (done_rows, total_rows) — 진행률 바용(total<=0이면 불확정)

    def __init__(self, side: str, path: str, sheet_name=None):
        super().__init__()
        self.side = side
        self.path = path
        self.sheet_name = sheet_name

    def run(self):
        try:
            last_emit = [0.0]

            def _on_progress(done_rows, total_rows):
                now = time.monotonic()
                if now - last_emit[0] < _PROGRESS_INTERVAL:
                    return
                last_emit[0] = now
                label = "A" if self.side == "a" else "B"
                self.progress.emit(
                    f"{label} 파일을 불러오는 중... {_fmt_progress(done_rows, total_rows)}")
                self.progress_n.emit(int(done_rows or 0), int(total_rows or 0))

            # 네이티브 집계 단위 = 이 읽기 한 번(읽기 설계 v2 8.2).
            scope = native.Scope("read:load")
            try:
                data = load_values_any(self.path, _on_progress, self.sheet_name, native_scope=scope)
            finally:
                log.info(scope.finish())
            self.done.emit(self.side, data)
        except Exception as e:
            log.warning("파일을 읽지 못했습니다: %s", self.path, exc_info=True)
            self.error.emit(file_errors.read_failure(e, self.path, f"{self.side.upper()} 파일을"))


class LoadWorker(QThread):
    """A/B 두 파일의 '값'만 병렬 로드(calamine는 GIL을 풀어 실제 병렬)."""
    done = pyqtSignal(object, object)   # a_data, b_data — 읽기 전용 값 캐시 참조
    error = pyqtSignal(object)
    progress = pyqtSignal(str)
    progress_n = pyqtSignal(int, int)  # A/B 합산 (done, total) — 진행률 바용

    def __init__(self, path_a, path_b, sheet_name=None):
        super().__init__()
        self.path_a = path_a
        self.path_b = path_b
        self.sheet_name = sheet_name

    def run(self):
        try:
            from concurrent.futures import ThreadPoolExecutor

            counts = {"a": (0, None), "b": (0, None)}
            lock = threading.Lock()
            last_emit = [0.0]

            def _make_progress(side):
                def _on_progress(done_rows, total_rows):
                    with lock:
                        counts[side] = (done_rows, total_rows)
                        now = time.monotonic()
                        if now - last_emit[0] < _PROGRESS_INTERVAL:
                            return
                        last_emit[0] = now
                        parts = [
                            f"{s.upper()} {_fmt_progress(d, t)}"
                            for s, (d, t) in counts.items() if d
                        ]
                        done_sum = sum(d for d, _ in counts.values())
                        totals = [t for _, t in counts.values()]
                        # 양쪽 total 을 모두 알 때만 확정, 하나라도 미상이면 0(불확정).
                        total_sum = sum(totals) if all(t for t in totals) else 0
                    self.progress.emit("불러오는 중... " + " · ".join(parts))
                    self.progress_n.emit(int(done_sum), int(total_sum))
                return _on_progress

            # 네이티브 집계 단위 = 이 읽기 한 번(읽기 설계 v2 8.2). 집계는 스레드 안전하다.
            scope = native.Scope("read:load")

            def _load(path, side):
                if not path:
                    return []
                try:
                    data = load_values_any(path, _make_progress(side), self.sheet_name,
                                           native_scope=scope)
                except Exception as e:
                    e.read_from = path, f"{side.upper()} 파일을"
                    raise
                uncached_formulas(path, self.sheet_name)      # 비교 완료 안내 · 저장 확인이 쓴다
                return data

            self.progress.emit("A/B 파일을 불러오는 중...")
            try:
                with ThreadPoolExecutor(max_workers=2) as ex:
                    fa = ex.submit(_load, self.path_a, "a")
                    fb = ex.submit(_load, self.path_b, "b")
                    a = fa.result()
                    b = fb.result()
                a, b = align_tables((self.path_a, self.path_b), (a, b))
            finally:
                log.info(scope.finish())

            self.progress.emit("비교하는 중...")
            self.done.emit(a, b)
        except Exception as e:
            path, who = getattr(e, "read_from", ("", ""))
            log.warning("파일을 읽지 못했습니다: %s", path, exc_info=True)
            self.error.emit(file_errors.read_failure(e, path, who))


class DiffWorker(QThread):
    """A/B 값 매트릭스의 비교(compute_diff)와 무거운 O(R×C) 스캔(변경 셀 수·키가 겹치거나 빈 행 수)을
    백그라운드에서 수행한다 — 과거엔 _on_loaded/_recompute_diff가 이를 UI 스레드에서 동기
    실행해 대형 데이터에서 로드 직후 프리즈가 생겼다.
    token/mode를 그대로 echo해 UI가 낡은 결과를 버리고(빠른 연속 키 변경 등) 상황별 후처리를
    하도록 한다. matrix/row_meta/row_masks는 동일 프로세스라 시그널로 참조 전달(복사 없음)."""
    # (token, matrix, row_meta, col_meta, row_masks, changed_count, dropped_count, mode,
    #  by_content — 키가 겹치거나 비어 내용으로 짝지은 화면 행 집합)
    done = pyqtSignal(int, object, object, object, object, int, int, str, object)
    error = pyqtSignal(str)

    def __init__(self, a_data, b_data, key_col, key_row, excluded_cols,
                 token: int, mode: str, want_dropped: bool = True,
                 col_meta=None):
        super().__init__()
        self.a_data = a_data
        self.b_data = b_data
        # 정수 · -1(행 순서) · 화면 열 튜플(묶은 키). 여기서는 넘기기만 한다 — 엔진이 모양을 가린다.
        self.key_col = key_col
        self.key_row = key_row
        self.excluded_cols = excluded_cols
        self.token = token
        self.mode = mode
        self.want_dropped = want_dropped
        # 화면 열 ↔ 파일 열. DiffView 가 계산해 넘긴다 — 여기서 따로 계산하면 화면이
        # 쓰는 것과 어긋날 수 있다(usable_col_meta 판정이 키에 달려 있다).
        self.col_meta = col_meta

    def run(self):
        try:
            # 열 매핑은 DiffView 가 이미 걸러서(usable_col_meta) 넘겨 준다.
            col_meta = self.col_meta
            by_content: set = set()
            matrix, row_meta = compute_diff(
                self.a_data, self.b_data, self.key_col, self.key_row, col_meta, by_content)
            # 행별 변경열 비트마스크 — 필터/미니맵/변경점 이동/변경 셀 수가 공유하는
            # 파생 상태. 변경 셀 수도 이 마스크에서 뽑아 O(R x C) 스캔을 두 번 돌지 않는다.
            row_masks = row_change_masks(matrix)
            cols = len(matrix[0]) if matrix else 0
            changed = count_changed_masked(
                row_masks, keep_mask(cols, self.excluded_cols))
            dropped = (count_dropped_key_rows(
                self.a_data, self.b_data, self.key_col, self.key_row, col_meta)
                if self.want_dropped else 0)
            self.done.emit(self.token, matrix, row_meta, col_meta, row_masks,
                           changed, dropped, self.mode, by_content)
        except Exception as e:
            self.error.emit(str(e))


class FormulaFlagWorker(QThread):
    """A/B 각 파일의 '수식 셀 좌표 집합'을 백그라운드로 로드한다.
    값은 calamine 캐시값으로 이미 표시되고, 이 워커는 그리드에서 수식 결과 셀을
    파랑 폰트로 구분하기 위한 좌표만 시트 XML을 직접 스캔해 로딩한다(대형 시트도 수십 ms)."""
    done = pyqtSignal(object, object)   # a_flags, b_flags — {(row0, col0)} 집합
    error = pyqtSignal(str)

    def __init__(self, path_a, path_b, sheet_name=None):
        super().__init__()
        self.path_a = path_a
        self.path_b = path_b
        self.sheet_name = sheet_name

    def run(self):
        try:
            af = load_formula_flags_any(self.path_a, self.sheet_name) if self.path_a else set()
            bf = load_formula_flags_any(self.path_b, self.sheet_name) if self.path_b else set()
            self.done.emit(af, bf)
        except Exception as e:
            self.error.emit(str(e))


class SheetDiffWorker(QThread):
    """A/B 파일의 각 시트가 서로 동일한지(값 매트릭스 비교) 백그라운드로 판정한다.
    폴더 diff처럼 '완전히 동일하지 않으면 변경'으로 보며(키 매칭 무관), 한쪽에만 있는 시트도 변경.
    변경점이 있는 시트 이름 집합을 done으로 방출 — 하단 시트 탭 노란색 표시에 사용."""
    done = pyqtSignal(object)   # set[str] — 변경점 있는 시트 이름
    error = pyqtSignal(str)

    def __init__(self, path_a, path_b, sheet_names):
        super().__init__()
        self.path_a = path_a
        self.path_b = path_b
        self.sheet_names = list(sheet_names)

    def _sheet_changed(self, name) -> bool:
        """원래 시트 블록 — 네이티브를 안 쓸 때와 네이티브가 거절한 시트에 쓴다."""
        try:
            va = load_values_any(self.path_a, None, name) if self.path_a else []
            vb = load_values_any(self.path_b, None, name) if self.path_b else []
            return va != vb                      # 한쪽에만 있으면 한쪽이 [] → 변경으로 잡힘
        except native.NativeRequiredError:
            raise
        except Exception:
            return True                          # 판정 실패는 보수적으로 변경 표시

    def run(self):
        # 네이티브 집계 단위 = 이 판정 한 번(읽기 설계 v2 8.2). 모드는 여기서 한 번 읽힌다.
        scope = native.Scope("read:sheet-diff")
        try:
            try:
                changed = native_read.changed_sheets(
                    [self.path_a, self.path_b], self.sheet_names, scope, 0, self._sheet_changed)
                self.done.emit(changed)
            except Exception as e:
                self.error.emit(str(e))
        finally:
            log.info(scope.finish())


class ValueNotesWorker(QThread):
    """값 외 차이(value_notes)를 뒤에서 확인한다 — find(stop) 의 결과를 보낸다. 화면의 시트와 시트 목록이 함께 쓴다.

    알리기만 하는 확인이라 읽지 못하면 오류 창 없이 None 을 보낸다. 파일이 expect {경로: 비교하려고 읽기 전의 상태} 와
    달라졌어도 그렇다 — 자리가 어긋난 셀을 표시하지 않는다(시트 목록은 자리를 쓰지 않아 {} 를 준다)."""
    done = pyqtSignal(object)

    def __init__(self, find, expect: dict):
        super().__init__()
        self.find, self.expect = find, expect

    def run(self):
        found = None
        try:
            time.sleep(0.1)              # 비교 결과가 먼저 그려지게 한다
            found = self.find(taking_turns(self.isInterruptionRequested))
            if changed_file(self.expect):
                found = None
        except Stopped:
            pass
        except Exception:
            log.warning("값 외 차이를 확인하지 못했습니다", exc_info=True)
        self.done.emit(found)


class FolderScanWorker(QThread):
    """폴더 비교를 백그라운드에서 3단계로 수행 — 목록을 먼저 띄우고 오래 걸리는 판정을 뒤로 미룬다.

    1단계: 바이트 비교까지만(deep=False) → done 으로 목록 즉시 전달.
    2단계: 바이트가 다른 쌍만 내용 비교로 재확인 → refined 로 정정 인덱스 전달.
    3단계: 값이 같은 쌍의 값 외 차이를 한 쌍씩 확인 → 다른 점이 있는 쌍마다 noted.
    전체 폴더(353쌍) 기준 1단계 0.6초 / 예전 단일 단계 7.5초. requestInterruption 이면 2 · 3단계를 그만둔다."""
    done = pyqtSignal(object)        # list[FolderEntry] — 1단계(바이트) 결과
    refined = pyqtSignal(object)     # list[int] — SAME 으로 정정할 entries 인덱스
    noted = pyqtSignal(int, object)  # (entries 인덱스, 값 외 차이 이름들) — VALUES_SAME 으로 바꿀 쌍
    progress = pyqtSignal(int, int)  # (done, total) — 1단계
    refine_progress = pyqtSignal(int, int)   # (done, total) — 2단계
    note_progress = pyqtSignal(int, int)     # (done, total) — 3단계. done == total 이면 끝났다
    error = pyqtSignal(object)

    def __init__(self, root_a, root_b):
        super().__init__()
        self.root_a = root_a
        self.root_b = root_b
        self.unread: list = []           # 열지 못한 하위 폴더의 이름

    def run(self):
        stop = self.isInterruptionRequested
        try:
            def report(signal):
                last = 0.0

                def emit(done, total):
                    nonlocal last
                    now = time.monotonic()
                    # 완료 시점(done==total)은 항상 보내고, 그 외엔 0.1s 스로틀.
                    if done >= total or now - last >= _PROGRESS_INTERVAL:
                        last = now
                        signal.emit(done, total)
                return emit

            for root in (self.root_a, self.root_b):
                failure = root and file_errors.folder_failure(root)
                if failure:              # 빈 폴더로 보면 반대쪽이 모두 '한쪽에만 있음' 이 된다
                    self.error.emit(failure)
                    return
            entries = compare_folders(self.root_a, self.root_b,
                                      progress=report(self.progress), deep=False, unread=self.unread)
            self.done.emit(entries)

            # 2단계 — 재저장 오탐(바이트는 다른데 값은 같음) 정정. 목록은 이미 떠 있다.
            # 네이티브 집계 단위 = 정밀 판정 한 번(읽기 설계 v2 8.2).
            scope = native.Scope("read:folder-refine")
            try:
                fixed = refine_modified(entries, progress=report(self.refine_progress), native_scope=scope, stop=stop)
            finally:
                log.info(scope.finish())
            if stop():
                return
            self.refined.emit(fixed)
            if fixed:
                for i, notes in pair_differences(entries, fixed, report(self.note_progress), stop):
                    self.noted.emit(i, notes)
        except Exception as e:
            log.warning("폴더를 비교하지 못했습니다", exc_info=True)
            self.error.emit(file_errors.read_failure(e, "", "폴더를"))


def copy_pairs(pairs, progress=None):
    """폴더 병합의 물리 복사 — 순수 함수(UI/Qt 비의존, 단위테스트 가능).

    pairs: [(src, dst, rel_path), ...]  — 호출부(UI 스레드)에서 미리 해결한 복사 목록.
    각 항목마다 대상 디렉터리를 만들고 copy_over 로 **내용만** 덮어쓴다(백업 .bak 은
    만들지 않음). 대상 옆 임시 파일에 다 복사하고 확인한 뒤 한 번에 바꾸므로, 복사가 도중에 실패해도
    대상은 원래 내용 그대로다. copy2 를 쓰면 원본의 읽기 전용 속성(P4 동기화만 된 파일)까지 대상에 옮겨져,
    체크아웃해 둔 대상이 병합 뒤 읽기 전용이 되고 다음 병합 · 저장이 막혔다(diff3_view 의
    템플릿 복사와 같은 이유). 그래서 이미 있는 대상은 자기 속성을 그대로 두고, 새로 만드는
    대상은 쓰기 가능으로 생긴다. 대상이 읽기 전용(P4 미체크아웃)이면 쓰기가 막혀 실패 목록에
    들어간다(내용은 건드리지 않음). 수정 시각도 원본에서 가져오지 않는다 — 폴더 비교 판정은
    바이트 · 내용으로 하고 mtime 은 각 파일 자기 캐시 키로만 쓰므로, 지금 시각이 오히려 안전하다.
    반환: (done, fails, merged_rels)
      done        : 성공 복사 수
      fails        : ["<rel>: <오류>", ...]
      merged_rels : 성공한 rel_path 목록(연파랑 '병합' 표시용)
    src 가 빈 값이면 스킵. progress(done_so_far, total) 콜백(선택).
    """
    total = len(pairs)
    done = 0
    fails = []
    merged_rels = []
    for i, (src, dst, rel) in enumerate(pairs):
        if not src:
            continue
        try:
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            copy_over(src, dst)
            done += 1
            merged_rels.append(rel)
        except OSError as ex:
            fails.append(f"{rel}: {file_errors.copy_line(ex, src, dst)}")
        if progress is not None:
            progress(i + 1, total)
    return done, fails, merged_rels


class FolderMergeWorker(QThread):
    """폴더 병합(파일 복사)을 백그라운드에서 수행 — 동기 복사로 인한 UI 프리즈 제거.
    복사 목록은 UI 스레드에서 미리 해결해 넘긴다(스레드 밖으로 FolderEntry/UI 접근 금지)."""
    done = pyqtSignal(int, object, object)  # (done_count, fails, merged_rels)
    progress = pyqtSignal(int, int)         # (done, total)
    error = pyqtSignal(str)

    def __init__(self, pairs):
        super().__init__()
        self.pairs = pairs   # [(src, dst, rel_path), ...]

    def run(self):
        try:
            last = [0.0]

            def _cb(done, total):
                now = time.monotonic()
                if done >= total or now - last[0] >= _PROGRESS_INTERVAL:
                    last[0] = now
                    self.progress.emit(done, total)

            done, fails, merged_rels = copy_pairs(self.pairs, progress=_cb)
            self.done.emit(done, fails, merged_rels)
        except Exception as e:
            self.error.emit(str(e))


class StagedMergeWorker(QThread):
    """staged(병합 준비) 셀을 파일에 기록.

    행 삭제로 수식이 새로 #REF! 가 되거나, 범위를 옮기지 못하는 차트 등이 있거나, 병합한 값이 배열 수식의 재계산으로
    사라지면 쓰지 않고 ref_breaks(SaveRisks) 를 낸다(done·error 대신).
    화면이 사용자에게 물은 뒤 allow_ref_breaks=True 로 다시 저장한다. 끝나면 recalc 에
    '통합문서에 수식이 있어 Excel 이 열 때 다시 계산한다' 가 남는다.

    여러 시트(extra_jobs)를 쓸 때는 **아무것도 쓰기 전에** 모든 시트의 #REF! 를 모아 묻는다.
    시트마다 쓰다가 뒤 시트에서 멈추면 앞 시트는 이미 파일에 들어가 있어, '예' 로 다시 저장하면
    앞 시트를 한 번 더 쓰게 된다(행 삭제가 두 번 됨).

    expect = {경로: 비교할 때의 (수정 시각, 크기)} — 파일을 바꾸기 직전에 다르면 쓰지 않고 changed_path 에
    그 경로를 두고 error 를 낸다. saved_stats 는 이 저장이 바꾼 직후의 상태다(앱이 쓴 것을 외부 변경으로 보지 않게).

    with_formulas = '수식 포함' 저장이면 {시트 이름: 머리글 행(0부터, 없으면 -1)}. 가져오는 셀이 수식이면 수식도 쓰고
    (formula_merge), 끝나면 formulas 에 결과(merge_notes.FormulaResult)가 남는다. 아니면 None 이고 값만 쓴다.
    """
    done = pyqtSignal(int)
    error = pyqtSignal(object)
    ref_breaks = pyqtSignal(object)

    def __init__(self, path_a, path_b, diff_matrix, row_meta, staged: dict,
                 sheet_name=None, src_path=None, src_sheet_name=None,
                 col_meta=None, extra_jobs=None, *, allow_ref_breaks=False, expect=None, with_formulas=None):
        # staged:   {(display_r, c): 'a_to_b'|'b_to_a'}
        # row_meta: [(orig_a_row, orig_b_row), ...]
        # extra_jobs: 같은 파일의 다른 시트들 [(diff_matrix, row_meta, staged, sheet_name, col_meta)] —
        #   2파일 화면에서 시트를 옮겨 다니며 준비한 것을 한 번에 쓴다(시트마다 차례로 쓴다).
        super().__init__()
        self.extra_jobs = list(extra_jobs or [])
        self.path_a = path_a
        self.path_b = path_b
        self.diff_matrix = diff_matrix
        self.row_meta = row_meta
        self.col_meta = col_meta   # 화면 열 ↔ 파일 열. None 이면 화면 열 = 파일 열
        self.staged = staged
        self.sheet_name = sheet_name   # 저장 대상 시트 (None이면 activeTab 폴백)
        # 서식 병합용 — 저장 대상의 반대편(소스) 파일 경로/시트.
        # 한 번의 저장은 한 방향만 활성(path_a 또는 path_b 하나만 채워짐)이라 단일 소스로 충분.
        self.src_path = src_path
        self.src_sheet_name = src_sheet_name
        self.allow_ref_breaks = allow_ref_breaks
        self.recalc = False
        self.expect = dict(expect or {})
        self.changed_path = None
        self.saved_stats: dict = {}
        self.manual_calc = False     # 수식이 있는 그 통합문서가 수동 계산(calcMode="manual")이다
        self.unmoved: set = set()    # 행 삭제에 맞춰 옮기지 못한 범위(SaveRisks.unmoved)
        self.with_formulas = with_formulas
        self.formulas = None         # '수식 포함' 저장의 결과
        self.notes = ""              # '수식 포함' 저장이 덮는 것(_notes_of)

    def run(self):
        try:
            jobs = [(self.diff_matrix, self.row_meta, self.staged, self.sheet_name, self.col_meta)]
            jobs += self.extra_jobs
            # 계획(패치 구성 · 빈 행 승격)은 쓰기 전에 모두 만든다 — 승격은 그 시트만 읽으므로
            # 앞 시트를 쓴 뒤와 결과가 같다.
            plans: list = []
            try:
                for job in jobs:
                    plans += self._plan_sheet(*job)
                allow = self.allow_ref_breaks
                if any(plan.formulas for plan in plans):
                    self.done.emit(self._write_with_formulas(plans, jobs))
                    return
                risks = SaveRisks() if allow else self._array_risks(jobs)
                if not allow and (len(jobs) > 1 or risks.lost):
                    self._collect_ref_breaks(plans, risks)
                    if risks.must_ask():
                        raise RefBreaksError(risks)
                    allow = True         # 모두 확인했다 — 쓰는 도중에 멈추지 않는다
                try:
                    total = self._write_plans(plans, allow)
                except RefBreaksError as e:
                    e.breaks.heads, e.breaks.rest = risks.heads, risks.rest
                    raise
            finally:
                for plan in plans:       # 쓰지 못한 계획의 집계도 닫는다(finish 는 한 번만 남는다)
                    if not plan.scope.finished:
                        log.info(plan.scope.finish())
            self.done.emit(total)
        except RefBreaksError as e:
            self.ref_breaks.emit(e.breaks)
        except Exception as e:
            # 저장하는 동안 바뀐 파일을 읽다 난 오류도 원인은 외부 변경이다
            self.changed_path = changed_by(e, self.expect)
            if not self.changed_path:
                log.warning("저장하지 못했습니다: %s", self.path_a or self.path_b, exc_info=True)
            self.error.emit(file_errors.save_failure(e, self.path_a or self.path_b, (self.src_path,)))

    def _plan_sheet(self, diff_matrix, row_meta, staged, sheet_name, col_meta) -> list:
        """한 시트의 쓸 것 → [_Plan] (방향마다 하나, 쓸 것이 없으면 빈 목록)."""
        plans = []
        # a2b는 B 파일에, b2a는 A 파일에 쓴다. 방향별 패치 구성은 순수 모듈에 위임.
        for direction, path in ((DIR_A2B, self.path_b), (DIR_B2A, self.path_a)):
            # 한쪽에만 있는 행은 행째로 — 화면 준비도 같은 규칙이라 보통은 그대로다.
            # 여기서 한 번 더 하는 것은 어떤 경로로 들어온 준비든 반쪽 행을 쓰지 않게.
            cells = expand_whole_rows(
                direction, diff_matrix, row_meta,
                {k for k, v in staged.items() if v == direction}, col_meta)
            # 소스에 없는 행은 지울 행 번호로 바로 넘긴다 — 빈 행 승격에 맡기지 않는다(deleted_rows)
            gone = deleted_rows(direction, diff_matrix, row_meta, cells)
            write = {k for k in cells if k[0] not in gone}
            write |= new_row_blanks(direction, diff_matrix, row_meta, write)
            # 값은 같고 수식만 다른 칸('수식 포함') — 값을 쓰지 않는다. 수식을 옮길 수 없으면 받는 칸이 그대로 남는다
            equal = (self._equal_cells(direction, diff_matrix, row_meta, write)
                     if self.with_formulas is not None else frozenset())
            patches, insert_rows, style_src = build_side_patches(
                direction, diff_matrix, row_meta, dict.fromkeys(write - equal, direction), col_meta)
            delete_rows: set[int] = set(gone.values())   # 1-based 행 번호
            if not ((patches or insert_rows or delete_rows or equal) and path):
                continue
            plan = None
            if self.with_formulas is not None:
                a2b = direction == DIR_A2B
                plan = formula_merge.FormulaPlan(
                    sheet_name, path, row_meta, col_meta, len(diff_matrix[0]) if diff_matrix else 0, int(a2b),
                    {None: (int(not a2b), self.src_path, self._src_sheet(sheet_name))},
                    [(r, c, None, diff_matrix[r][c][2 if a2b else 1] if row_meta[r][int(a2b)] is not None else None,
                      diff_matrix[r][c][1 if a2b else 2]) for r, c in sorted(write)],
                    list(insert_rows), self.with_formulas.get(sheet_name, -1), sheet_name in self.with_formulas)
            # 네이티브 집계 단위 = 이 방향의 저장 하나(memo 2.1). 승격 전에 만들어
            # 승격 · 서식 읽기 · 저장 검증에 그대로 넘긴다. 모드는 여기서 한 번 읽힌다.
            scope = native.Scope("two-way " + direction)
            try:
                # insert_rows 도 넘긴다 — 새 행이 값을 채우는 열은 '빈 열' 이
                # 아니다. 안 넘기면 그 열을 지워 놓고 새 행은 값을 갖는 꼴이 돼
                # 저장 검증이 막는다.
                def promote(patches, rows, deletes=delete_rows, scope=scope):
                    return _promote_empty_cols_to_delete(
                        patches, deletes, path, sheet_name,
                        insert_rows=rows, promote_rows=False, native_scope=scope)
                rows = list(insert_rows.values())
                patches, delete_rows, del_cols = (
                    formula_merge.promote(patches, rows, plan, promote) if plan is not None
                    else promote(patches, rows))
            except BaseException:
                log.info(scope.finish())
                raise
            # 삭제 승격으로 사라진 patch 키의 서식 매핑 제거
            style_src = {k: v for k, v in style_src.items() if k in patches}
            if not (patches or insert_rows or delete_rows or del_cols or plan is not None and plan.cells):
                log.info(scope.finish())
                continue
            # 새 행의 결과가 빈 수식은 준비에 없지만 수식으로 쓰므로 함께 센다 — 완료 창의 두 수가 어긋나지 않게
            n = len(cells) + (sum(c.show not in cells for c in plan.cells) if plan is not None else 0)
            plans.append(_Plan(path, sheet_name, patches, list(insert_rows.values()),
                               delete_rows, del_cols, style_src, n, scope,
                               plan and plan.slots, plan))
        return plans

    @staticmethod
    def _equal_cells(direction, matrix, row_meta, cells) -> set:
        """받는 파일에 있는 행의 칸 가운데 두 값이 같은 것."""
        t = int(direction == DIR_A2B)
        return {(r, c) for r, c in cells if row_meta[r][t] is not None and matrix[r][c][1] == matrix[r][c][2]}

    def _src_sheet(self, sheet_name):
        # 서식 소스 시트 — 다른 시트를 쓸 땐 그 시트(같은 이름)에서 가져온다
        return self.src_sheet_name if sheet_name == self.sheet_name else sheet_name

    def _array_risks(self, jobs, plans=()) -> SaveRisks:
        """여러 칸을 채우는 배열 수식의 범위에 쓰는 칸 — 비교할 때 읽어 둔 범위를 쓴다(없으면 여기서 읽는다).
        plans = '수식 포함' 저장의 계획 — 두 파일의 배열 수식이 같아 그대로 두는 범위는 세지 않는다."""
        kept = {(plan.path, plan.sheet): plan.formulas for plan in plans}
        risks = SaveRisks()
        for matrix, row_meta, staged, sheet, col_meta in jobs:
            for direction, path in ((DIR_A2B, self.path_b), (DIR_B2A, self.path_a)):
                arrays = array_ranges(path, sheet) if path else ()
                if (path, sheet) in kept:
                    arrays = kept[path, sheet].kept_arrays(arrays)
                if arrays:
                    eff = merge_notes.array_effects(matrix, row_meta, col_meta, staged,
                                                    merge_notes.layout2(direction), arrays)
                    risks.lost += [merge_notes.cell_name(sheet, r, c) for r, c in eff.lost]
                    risks.heads += eff.heads
                    risks.rest += eff.rest
        return risks

    @staticmethod
    def _notes_of(jobs, plans, risks) -> str:
        """'수식 포함' 저장의 완료 창에 적을, 덮이는 것 — 화면은 수식 위치를 아직 읽지 않았을 수 있고 두 파일의 배열
        수식이 같은지도 모른다."""
        by_sheet = {plan.sheet: plan for plan in plans}
        found, tail = [], 0
        for matrix, row_meta, staged, sheet, col_meta in jobs:
            if sheet in by_sheet:
                plan = by_sheet[sheet].formulas
                direction = DIR_A2B if plan.tgt else DIR_B2A
                layout = merge_notes.layout2(direction)
                found.append(merge_notes.merge_effects(matrix, row_meta, col_meta, staged, layout, plan.now,
                                                       {direction: plan.formulas.get(None, ({},))[0]}, True))
                tail += merge_notes.misplaced_new_rows(row_meta, staged, layout)
        return " · ".join(t for t in (
            merge_notes.effects_text(merge_notes.Effects(*map(sum, zip(*found)))) if found else "",
            merge_notes.array_text(merge_notes.ArrayEffects(risks.lost, risks.heads, risks.rest)),
            merge_notes.tail_rows_text(tail)) if t)

    def _collect_ref_breaks(self, plans, risks) -> None:
        """행을 지우는 시트를 임시 파일에 미리 써 보고 물을 것을 risks 에 모은다(원본은 읽기만)."""
        import tempfile
        for path, sheet, patches, inserts, deletes, del_cols, style_src, _n, scope, *_formulas in plans:
            if not deletes and not (inserts and array_ranges(path, sheet)):
                continue                 # #REF! 는 행 삭제에서, 새 행의 값이 사라지는 것은 배열 수식 자리에서만 생긴다
            with tempfile.TemporaryDirectory(prefix="em_refcheck_") as td:
                info: dict = {}
                _write_patches_to_file(
                    path, patches, inserts, deletes, del_cols, sheet,
                    self.src_path, self._src_sheet(sheet), style_src,
                    out_path=os.path.join(td, os.path.basename(path)),
                    native_scope=scope, allow_ref_breaks=True, info=info)
                breaks = info.get("ref_breaks") or []
                for other in plans:          # 같은 저장이 덮거나 지우는 다른 시트의 칸은 묻지 않는다
                    if other.path == path and other.sheet != sheet:
                        breaks = formula_merge.open_breaks(breaks, other.sheet, other.patches, other.deletes)
                risks.extend(breaks)
                risks.unmoved |= info.get("unmoved") or set()
                risks.lost += info.get("array_cells") or []

    def _write_with_formulas(self, plans, jobs) -> int:
        """'수식 포함' 저장 → 준비한 칸 수. 작업 사본에 모든 시트의 값을 쓴 다음 수식을 옮겨 쓰고, 물을 것이 없을 때만
        원본을 바꾼다 — 옮길 수 없는 수식은 끝까지 써 보아야 안다."""
        risks, works, total = self._array_risks(jobs, plans), {}, 0
        self.notes = self._notes_of(jobs, plans, risks)
        by_path: dict = {}
        for plan in plans:
            by_path.setdefault(plan.path, []).append(plan)
        try:
            for path, group in by_path.items():
                if _is_file_locked(path):
                    raise PermissionError(f"파일을 저장할 수 없습니다.\n{path}")
                work = works[path] = temp_beside(path, ".em_sheets")
                shutil.copyfile(path, work)
                info, breaks = {}, []
                for plan in group:
                    if plan.patches or plan.inserts or plan.deletes or plan.del_cols:
                        self._write_plan(plan, True, base=work, info=info)
                        deleted = info["moved"][plan.sheet][0]
                        breaks = formula_merge.open_breaks(breaks, plan.sheet, plan.patches, deleted, plan.slots.keep)
                        breaks += formula_merge.open_breaks(info.pop("ref_breaks", None) or [], plan.sheet, {}, deleted)
                    total += plan.n_cells
                scope = native.Scope("two-way formulas")
                try:
                    done = formula_merge.finish(work, [plan.formulas for plan in group], info.get("moved") or {},
                                                native_scope=scope)
                finally:
                    log.info(scope.finish())
                risks.extend(formula_merge.left_breaks(breaks, done))
                risks.unmoved |= info.get("unmoved") or set()
                risks.lost += info.get("array_cells") or []
                risks.blank += [name for _sheet, _cell, name in done.blank]
                self.recalc = self.recalc or done.written
                self.manual_calc = self.manual_calc or done.manual
                self.formulas = done.result          # 한 번의 저장은 한 방향이라 받는 파일은 하나다
                total -= len(done.result.skipped) + done.as_is
            if risks.must_ask() and not self.allow_ref_breaks:
                raise RefBreaksError(risks)
            for path in by_path:
                self._saved(path, replace_file(works[path], path, expect=self.expect))
        finally:
            for work in works.values():
                if os.path.exists(work):
                    os.remove(work)
        return total

    def _write_plans(self, plans, allow_ref_breaks) -> int:
        """계획들을 파일에 쓴다 → 준비한 칸 수 합.

        한 파일에 시트 여럿을 쓰면 **모두 되거나 하나도 안 되게** 한다 — 사본에 차례로 쓰고, 다
        성공하면 그 사본으로 원본을 한 번에 바꾼다(3파일 Merge3Worker 처럼). 예전엔 원본에 시트마다
        차례로 써서, 뒤 시트가 실패하면(예: 받는 파일에 그 시트가 없음) 앞 시트는 이미 파일에 들어간 채
        '작업 실패' 로 끝났다. 화면은 저장 안 된 준비로 남고, 다음 저장은 앱이 쓴 변경 때문에 '파일이
        이 화면 밖에서 바뀌었습니다' 로 막혔다(검수 보완 F1)."""
        by_path: dict = {}
        for plan in plans:
            by_path.setdefault(plan[0], []).append(plan)
        total = 0
        for path, group in by_path.items():
            if len(group) == 1:
                total += self._write_plan(group[0], allow_ref_breaks)
                continue
            if _is_file_locked(path):
                raise PermissionError(f"파일을 저장할 수 없습니다.\n{path}")
            work = temp_beside(path, ".em_sheets")
            try:
                shutil.copyfile(path, work)     # 내용만 — 원본의 속성은 원본 자리에 남는다
                n = 0
                for plan in group:
                    n += self._write_plan(plan, allow_ref_breaks, base=work)
                self._saved(path, replace_file(work, path, expect=self.expect))
            finally:
                if os.path.exists(work):
                    os.remove(work)
            total += n
        return total

    def _saved(self, path, stat):
        self.saved_stats[path] = stat
        self.expect.pop(path, None)      # 이제 우리가 쓴 상태다

    def _write_plan(self, plan, allow_ref_breaks, base=None, info=None) -> int:
        """계획 하나를 파일에 쓴다 → 준비한 칸 수. base 를 주면 원본 대신 그 사본을 고친다."""
        path, sheet, patches, inserts, deletes, del_cols, style_src, n_cells, scope, slots, _formulas = plan
        winfo: dict = {} if info is None else info
        try:
            _write_patches_to_file(
                base or path, patches, inserts, deletes, del_cols, sheet,
                self.src_path, self._src_sheet(sheet), style_src,
                native_scope=scope, allow_ref_breaks=allow_ref_breaks, info=winfo,
                expect=None if base else self.expect, **({"formulas": slots} if slots else {}))
        finally:
            log.info(scope.finish())
        if not base:
            self._saved(path, winfo.get("saved_stat"))
        self.recalc = self.recalc or bool(winfo.get("recalc"))
        self.manual_calc = self.manual_calc or bool(winfo.get("manual_calc"))
        self.unmoved |= winfo.get("unmoved") or set()
        # 저장 완료 안내는 **준비한 칸 수** — 화면의 '○개 셀 대기 중' 과
        # 같은 단위다. 예전엔 새 행·지운 행을 1 로 세서, 칸 40개를 준비한
        # 새 행 2개가 '2개 셀이 저장됐습니다' 로 나왔다.
        return n_cells
