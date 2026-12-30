"""3파일 비교 백그라운드 워커 — 읽기·비교·시트 변경 판정·저장.

2파일 워커(workers.py)와 같은 틀이다: 결과는 시그널로 참조 전달, 비교는 token/mode 를 그대로
돌려줘 화면이 낡은 결과를 버린다.
"""
import os
import shutil
import threading
import time

from PyQt5.QtCore import QThread, pyqtSignal

from .colref import column_index_from_string
from .diff3_engine import SRC_LEFT, SRC_RIGHT, compute_diff3, conflict_masks, count_dropped3, renumbered_keys
from .diff_engine import count_changed_masked, keep_mask, row_change_masks
from .loaders import (align_tables, array_ranges, load_formula_flags_any, load_values_any,
                      uncached_formulas)
from .merge3_build import build_merge3_patches, deleted_rows3
from .file_replace import changed_by, replace_file
from .merge_notes import array_effects, cell_name, layout3, merge_effects, misplaced_new_rows
from .xlsx_writer import (RefBreaksError, SaveRisks, _is_file_locked, _promote_empty_cols_to_delete,
                          _write_patches_to_file)
from . import file_errors, formula_merge, native, native_read
from .logutil import log

_PROGRESS_INTERVAL = 0.1
_LABELS = ("왼쪽", "가운데", "오른쪽")


class Load3Worker(QThread):
    """세 파일의 값을 병렬로 읽는다(calamine 은 GIL 을 풀어 실제로 병렬)."""
    done = pyqtSignal(object, object, object)   # 세 행렬은 읽기 전용 값 캐시 참조
    error = pyqtSignal(object)
    progress = pyqtSignal(str)

    def __init__(self, paths, sheet_name=None, shown=None):
        super().__init__()
        self.paths = tuple(paths)          # (왼쪽, 가운데 원본 사본, 오른쪽)
        self.shown = tuple(shown or paths)   # 사본을 읽을 때 사용자가 아는 경로
        self.sheet_name = sheet_name

    def run(self):
        try:
            from concurrent.futures import ThreadPoolExecutor
            counts = [0, 0, 0]
            lock = threading.Lock()
            last = [0.0]

            def loader(i):
                def on_progress(done_rows, _total):
                    with lock:
                        counts[i] = done_rows or 0
                        now = time.monotonic()
                        if now - last[0] < _PROGRESS_INTERVAL:
                            return
                        last[0] = now
                        parts = [f"{_LABELS[k]} {counts[k]:,}행" for k in range(3) if counts[k]]
                    self.progress.emit("불러오는 중... " + " · ".join(parts))

                def run_one():
                    p = self.paths[i]
                    if not p:
                        return []
                    try:
                        data = load_values_any(p, on_progress, self.sheet_name, native_scope=scope)
                    except Exception as e:
                        e.read_from = p, f"{_LABELS[i]} 파일을", self.shown[i]
                        raise
                    uncached_formulas(p, self.sheet_name)     # 비교 완료 안내 · 저장 확인이 쓴다
                    return data
                return run_one

            # 네이티브 집계 단위 = 이 읽기 한 번(읽기 설계 v2 8.2).
            scope = native.Scope("read:load")
            self.progress.emit("세 파일 읽는 중...")
            try:
                with ThreadPoolExecutor(max_workers=3) as ex:
                    futs = [ex.submit(loader(i)) for i in range(3)]
                    data = align_tables(self.paths, [f.result() for f in futs])
            finally:
                log.info(scope.finish())
            self.done.emit(*data)
        except Exception as e:
            path, who, shown = getattr(e, "read_from", ("", "", ""))
            log.warning("파일을 읽지 못했습니다: %s", shown, exc_info=True)
            self.error.emit(file_errors.read_failure(e, path, who, shown))


class Diff3Worker(QThread):
    # (token, matrix, row_meta3, col_meta3, row_masks, conflict_masks, changed, dropped, mode,
    #  ambiguous — 내용으로 짝지은 화면 행 집합, renumbered — 키 열의 번호를 다시 매긴 파일이 있나)
    done = pyqtSignal(int, object, object, object, object, object, int, int, str, object, bool)
    error = pyqtSignal(str)

    def __init__(self, left, base, right, key_col, key_row, excluded_cols, token, mode,
                 col_meta3=None, sources=(0, 2)):
        super().__init__()
        self.data = (left, base, right)
        self.sources = sources              # 병합 출처로 쓰는 파일 자리 — 이 시트가 없는 파일은 뺀다
        self.key_col = key_col
        self.key_row = key_row
        self.excluded_cols = set(excluded_cols)
        self.token = token
        self.mode = mode
        self.col_meta3 = col_meta3

    def run(self):
        try:
            ambiguous = set()
            matrix, row_meta = compute_diff3(*self.data, self.key_col, self.key_row,
                                             self.col_meta3, ambiguous)
            masks = row_change_masks(matrix)
            cmasks = conflict_masks(matrix)
            cols = len(matrix[0]) if matrix else 0
            changed = count_changed_masked(masks, keep_mask(cols, self.excluded_cols))
            dropped = count_dropped3(*self.data, self.col_meta3, self.key_col, self.key_row)
            # 행이 많으면 오래 걸려 화면이 아니라 여기서 본다(자동 병합을 막을 이유 — Diff3View._risk_of)
            renumbered = any(renumbered_keys(self.data[1], self.data[i], i, self.col_meta3,
                                             self.key_col, self.key_row) for i in self.sources)
            self.done.emit(self.token, matrix, row_meta, self.col_meta3, masks, cmasks,
                           changed, dropped, self.mode, ambiguous, renumbered)
        except Exception as e:
            self.error.emit(str(e))


class Sheet3DiffWorker(QThread):
    """시트마다 '왼쪽이나 오른쪽이 가운데와 다른가'(값 매트릭스 비교, 키 무관). 하단 탭 색칠과
    '열어 보지 않은 시트에 변경이 있다' 안내에 쓴다."""
    done = pyqtSignal(object)
    error = pyqtSignal(str)

    def __init__(self, paths, sheet_names):
        super().__init__()
        self.paths = tuple(paths)
        self.sheet_names = list(sheet_names)

    def _sheet_changed(self, name) -> bool:
        """원래 시트 블록 — 네이티브를 안 쓸 때와 네이티브가 거절한 시트에 쓴다."""
        try:
            vl, vb, vr = (load_values_any(p, None, name) if p else []
                          for p in self.paths)
            return vl != vb or vr != vb
        except native.NativeRequiredError:
            raise
        except Exception:
            return True                  # 판정 실패는 보수적으로 변경

    def run(self):
        # 네이티브 집계 단위 = 이 판정 한 번(읽기 설계 v2 8.2). 기준 = 가운데(1).
        scope = native.Scope("read:sheet3-diff")
        try:
            try:
                changed = native_read.changed_sheets(
                    list(self.paths), self.sheet_names, scope, 1, self._sheet_changed)
                self.done.emit(changed)
            except Exception as e:
                self.error.emit(str(e))
        finally:
            log.info(scope.finish())


class Formula3Worker(QThread):
    """세 파일의 수식 칸 좌표 — 병합 준비가 수식을 값으로 덮거나 새 행의 수식을 값으로 가져오는지 세는 데 쓴다."""
    done = pyqtSignal(object)            # {역할: {(행, 열)}}

    def __init__(self, paths: dict, sheet_name):
        super().__init__()
        self.paths = dict(paths)
        self.sheet_name = sheet_name

    def run(self):
        out = {role: set() for role in self.paths}
        try:
            for role, p in self.paths.items():
                out[role] = load_formula_flags_any(p, self.sheet_name)
        except Exception:                    # 저장이 이 결과를 기다릴 수 있다 — 읽지 못해도 꼭 알린다
            log.warning("수식 위치를 읽지 못했습니다: %s", self.sheet_name, exc_info=True)
        self.done.emit(out)


def _count_filled(letters, matrix, col_meta) -> int:
    """지운 열 가운데 가운데 원본에 값이 있던 열 수 — 서식만 있던 빈 열은 사용자에게 지워진 것이 아니다."""
    if not letters:
        return 0
    cols = {column_index_from_string(x) - 1 for x in letters}
    return sum(1 for c in range(len(matrix[0]) if matrix else 0)
               if (col_meta[c][1] if col_meta else c) in cols
               and any(row[c][2] != "" for row in matrix))


def write_merge3(template: str, out_path: str, sheets: list, sources: dict, *,
                 allow_ref_breaks: bool = True, info: dict | None = None,
                 expect: dict | None = None, with_formulas: dict | None = None, settled: dict | None = None) -> int:
    """결과 = 가운데 원본(template) + 모든 시트의 결정. 쓴 칸·행 수를 돌려준다.

    sheets  : [(시트 이름, matrix, row_meta3, col_meta3, decisions)] — 결정이 없는 시트도 된다.
    sources : {SRC_LEFT: 경로, SRC_RIGHT: 경로} — 서식을 가져올 파일.

    **언제나 원본에서 새로 만든다.** 결정 좌표는 원본 기준이라, 이미 고친 결과 파일 위에 다시
    쓰면 지운 행·붙인 행만큼 좌표가 어긋난다(2파일에서 실측된 '두 번째 저장이 엉뚱한 행에'
    사고). 그래서 원본을 옆 작업 파일로 떠서 시트마다 차례로 고치고, 끝까지 성공했을 때만
    결과 파일과 바꾼다 — 중간에 실패하면 결과 파일은 그대로다.

    allow_ref_breaks=False 면 모든 시트를 쓴 뒤 행 삭제로 새로 #REF! 가 된 수식을 모아
    RefBreaksError 로 알리고 결과 파일은 바꾸지 않는다(한 번에 묻도록 시트마다 멈추지 않는다). 범위를 옮기지 못하는
    차트 등과 배열 수식이 다시 계산할 칸도 같다(SaveRisks).
    info 를 주면 {"recalc", "manual_calc", "ref_breaks", "unmoved"} 를 채운다(_write_patches_to_file). "counts" 는 결과가
    원본과 달라진 것의 합계(모든 시트) — 저장 완료 창이 이 숫자를 그대로 보인다. "saved_stat" 은 바꾼 직후
    결과 파일의 (수정 시각, 크기). expect = {경로: 비교할 때의 상태} 가 바꾸기 직전에 다르면 쓰지 않고
    FileChangedError 를 낸다(replace_file).
    with_formulas = '수식 포함' 저장이면 {시트 이름: 머리글 행(0부터, 없으면 -1)} — 행 · 열의 연결이 불확실해 수식을 값으로 둘
    시트는 넣지 않는다. info["formulas"] 에 결과(merge_notes.FormulaResult)가 남는다. 아니면 None 이고 값만 쓴다.
    settled = {시트 이름: 이미 같은 방법으로 저장한 칸들} — 빈 셀이 되는지 다시 묻지 않는다.
    """
    info = {} if info is None else info
    counts = dict.fromkeys(("cells", "new_rows", "del_rows", "del_cols",
                            "formulas", "blanks", "errors", "tail", "array_lost", "array_rest"), 0)
    risks = SaveRisks()
    plans, breaks = [], []               # '수식 포함' — 시트마다의 계획, 지금까지 #REF! 가 된 수식
    target = out_path
    if _is_file_locked(target):
        raise PermissionError(f"파일을 저장할 수 없습니다.\n{target}")
    # 저장할 때마다 다른 이름 — 값 캐시 열쇠가 (경로, 수정 시각, 시트)라 같은 이름을 다시 쓰면
    # 수정 시각이 겹칠 때 지난번 작업 파일의 값을 '저장 전 값'으로 읽을 수 있다.
    stage = f"{target}.em3_{os.getpid()}_{time.monotonic_ns()}"
    total = 0
    # 네이티브 집계 단위 = 이 3파일 저장 전체 하나(memo 2.1) — 시트마다의 승격과 저장에 넘긴다.
    scope = native.Scope("three-way")
    try:
        shutil.copyfile(template, stage)
        for name, matrix, row_meta, col_meta, decisions in sheets:
            if not decisions:
                continue
            # 지운 행은 행 번호로 바로 넘긴다 — 빈 행 승격에 맡기지 않는다(merge_build.deleted_rows)
            gone = deleted_rows3(matrix, row_meta, decisions)
            patches, inserts, style_src = build_merge3_patches(
                matrix, row_meta, col_meta,
                {k: d for k, d in decisions.items() if k[0] not in gone})
            insert_list = list(inserts.values())
            plan = None
            if with_formulas is not None:
                plan = _formula_plan(template, name, matrix, row_meta, col_meta, decisions, gone, inserts, sources,
                                     with_formulas)
                plans.append(plan)

            def promote(patches, rows, gone=gone, name=name):
                return _promote_empty_cols_to_delete(
                    patches, set(gone.values()), stage, name, insert_rows=rows,
                    promote_rows=False, native_scope=scope)
            patches, delete_rows, del_cols = (
                formula_merge.promote(patches, insert_list, plan, promote) if plan is not None
                else promote(patches, insert_list))
            style_src = {k: v for k, v in style_src.items() if k in patches}
            if patches or insert_list or delete_rows or del_cols:
                src = {tag: (p, name) for tag, p in sources.items() if p}
                _write_patches_to_file(stage, patches, insert_list, delete_rows, del_cols,
                                       name, src, None, style_src, native_scope=scope,
                                       info=info, **({"formulas": plan.slots} if plan is not None else {}))
                if plan is not None:
                    breaks = formula_merge.open_breaks(breaks, name, patches, info["moved"][name][0], plan.slots.keep)
                    breaks += formula_merge.open_breaks(info.pop("ref_breaks", None) or [], name, {}, info["moved"][name][0])
            total += len(patches) + len(insert_list) + len(delete_rows)
            eff = merge_effects(matrix, row_meta, col_meta, decisions, layout3(),
                                load_formula_flags_any(template, name) if patches or insert_list else None,
                                {tag: load_formula_flags_any(p, name) for tag, p in sources.items() if p}
                                if insert_list or plan is not None else None, plan is not None)
            boxes = array_ranges(template, name)
            arrays = array_effects(matrix, row_meta, col_meta, decisions, layout3(),
                                   boxes if plan is None else plan.kept_arrays(boxes))
            risks.lost += [cell_name(name, r, c) for r, c in arrays.lost]
            risks.heads += arrays.heads
            for key, n in (("cells", len(patches)), ("new_rows", len(insert_list)),
                           ("del_rows", len(delete_rows)), ("del_cols", _count_filled(del_cols, matrix, col_meta)),
                           ("formulas", eff.formulas or 0), ("blanks", eff.blanks), ("errors", eff.errors),
                           ("array_rest", arrays.rest),
                           ("tail", misplaced_new_rows(
                               row_meta, {k: d for k, d in decisions.items() if k[0] in inserts},
                               layout3()))):
                counts[key] += n
        if with_formulas is not None:
            done = formula_merge.finish(stage, plans, info.get("moved") or {}, native_scope=scope)
            info["formulas"] = done.result
            info["ref_breaks"] = formula_merge.left_breaks(breaks, done)
            info["recalc"] = bool(info.get("recalc") or done.written)
            info["manual_calc"] = bool(info.get("manual_calc") or done.manual)
            risks.blank += [cell for sheet, at, cell in done.blank if at not in (settled or {}).get(sheet, ())]
            counts["cells"] += done.alone     # 값은 같고 수식만 바뀐 셀
            total += done.alone
        risks.extend(info.get("ref_breaks") or [])
        risks.unmoved |= info.get("unmoved") or set()
        risks.lost += info.get("array_cells") or []
        counts["array_lost"] = len(risks.lost)
        risks.rest, risks.formulas = counts["array_rest"], counts["formulas"]
        if risks.must_ask() and not allow_ref_breaks:
            raise RefBreaksError(risks)
        info["saved_stat"] = replace_file(stage, target, expect=expect)
        info["counts"] = counts
    except Exception:
        if os.path.exists(stage):
            os.remove(stage)
        raise
    finally:
        log.info(scope.finish())
    return total


def _formula_plan(template, name, matrix, row_meta, col_meta, decisions, gone, inserts, sources, with_formulas):
    """한 시트의 '수식 포함' 계획(formula_merge.FormulaPlan) — 수식마다 가져오는 파일이 다를 수 있다."""
    at = {SRC_LEFT: 0, SRC_RIGHT: 2}
    cells = []
    for (r, c), tag in decisions.items():
        if row_meta[r][1] is not None and r not in gone:
            value = matrix[r][c][at[tag] + 1]
            cells.append((r, c, tag, matrix[r][c][2], value))
    shown = {m[1]: c for c, m in enumerate(col_meta)} if col_meta else {}
    for r, row in inserts.items():
        cells += [(r, shown.get(col, col), ref[0], None, value) for col, value, ref in row if ref is not None]
    return formula_merge.FormulaPlan(
        name, template, row_meta, col_meta, len(matrix[0]) if matrix else 0, 1,
        {tag: (i, sources.get(tag), name) for tag, i in at.items()}, sorted(cells, key=lambda x: x[:2]), list(inserts),
        with_formulas.get(name, -1), name in with_formulas)


class Merge3Worker(QThread):
    """write_merge3 를 돌린다. 행 삭제로 새 #REF! 가 생기면 쓰지 않고 ref_breaks 를 낸다
    (StagedMergeWorker 와 같다). 결과 파일이 외부에서 바뀌었으면(expect) 쓰지 않고 changed_path 를 두고
    error 를 낸다. recalc = 결과 통합문서에 수식이 있어 열 때 다시 계산한다."""
    done = pyqtSignal(int)
    error = pyqtSignal(object)
    ref_breaks = pyqtSignal(object)

    def __init__(self, template, out_path, sheets, sources, *, allow_ref_breaks=False, expect=None,
                 with_formulas=None, settled=None):
        super().__init__()
        self.with_formulas, self.settled = with_formulas, settled      # '수식 포함' 저장(write_merge3)
        self.formulas = None                     # 그 결과(merge_notes.FormulaResult)
        self.args = (template, out_path, sheets, sources)
        self.allow_ref_breaks = allow_ref_breaks
        self.recalc = False
        self.manual_calc = False
        self.expect = expect
        self.changed_path = None
        self.saved_stat = None
        self.unmoved = set()             # 행 삭제에 맞춰 옮기지 못한 범위(SaveRisks.unmoved)
        self.counts = None               # 결과에 실제로 들어간 것(write_merge3 의 counts)

    def run(self):
        try:
            info: dict = {}
            n = write_merge3(*self.args, allow_ref_breaks=self.allow_ref_breaks, info=info,
                             expect=self.expect, with_formulas=self.with_formulas, settled=self.settled)
            self.formulas = info.get("formulas")
            self.recalc = bool(info.get("recalc"))
            self.manual_calc = bool(info.get("manual_calc"))
            self.unmoved = info.get("unmoved") or set()
            self.counts = info.get("counts")
            self.saved_stat = info.get("saved_stat")
            self.done.emit(n)
        except RefBreaksError as e:
            self.ref_breaks.emit(e.breaks)
        except Exception as e:
            self.changed_path = changed_by(e, self.expect)
            template, out, _sheets, sources = self.args
            if not self.changed_path:
                log.warning("저장하지 못했습니다: %s", out, exc_info=True)
            self.error.emit(file_errors.save_failure(e, out, (template, *sources.values())))
