"""xlsx 저장 — sheet XML 직접 패치로 수식 보존 기록 (excel_diff_merge.py에서 분리)."""
import bisect
import os
import posixpath
import re
import zipfile
from copy import deepcopy
from collections import defaultdict, namedtuple

from lxml import etree
from .colref import get_column_letter, column_index_from_string

from . import cell_scan, native, ooxml, row_shift
from .constants import ErrorText
from .file_errors import explained
from .file_replace import replace_file, temp_beside
from .logutil import log


_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_COL_RE = re.compile(r"([A-Z]+)(\d+)")

# 자주 쓰는 네임스페이스 태그(Clark 표기) — 반복 f-string 생성 제거.
_TAG_SHEETDATA = f"{{{_NS}}}sheetData"
_TAG_ROW = f"{{{_NS}}}row"
_TAG_C = f"{{{_NS}}}c"
_TAG_F = f"{{{_NS}}}f"
_TAG_V = f"{{{_NS}}}v"
_TAG_IS = f"{{{_NS}}}is"
_TAG_T = f"{{{_NS}}}t"
_TAG_R = f"{{{_NS}}}r"
_TAG_SI = f"{{{_NS}}}si"
_XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

# 저장하며 패키지에서 빼는 부품. 여기 넣은 것은 그것을 가리키는 **선언·관계까지** 함께
# 걷어낸다 — 부품만 빼고 참조를 남기면 Excel 이 열 때마다 "내용에 문제가 있습니다" 복구
# 창을 띄운다. 실제로 그렇게 나갔다(40_Build 의 5개 파일, .xlsx 3 / .xlsm 2).
_DROP_PARTS = frozenset({"xl/calcChain.xml"})


def _cell_ref(r: int, c: int) -> str:
    return f"{get_column_letter(c + 1)}{r + 1}"


def _cell_parts(c_el) -> tuple:
    """셀 <c> 의 첫 <v> · <f> · <is>(없으면 None). find() 를 세 번 부르는 것과 같은 결과인데, 칸이
    수십만 개인 시트에서 네 배 넘게 빠르다(실측 37만 칸 2.1 → 0.5초)."""
    v_el = f_el = is_el = None
    for ch in c_el:
        tag = ch.tag
        if tag == _TAG_V:
            if v_el is None:
                v_el = ch
        elif tag == _TAG_F:
            if f_el is None:
                f_el = ch
        elif tag == _TAG_IS and is_el is None:
            is_el = ch
    return v_el, f_el, is_el


def _inline_text(is_el) -> str:
    """인라인 문자열 <is> / 공유 문자열 <si> 의 보이는 글자 — 바로 아래 <t> 와 서식 조각 <r><t>.
    발음 표기(<rPh>)는 보이는 글자가 아니다(Excel 과 같다)."""
    parts = []
    for child in is_el:
        if child.tag == _TAG_T:
            parts.append(child.text or "")
        elif child.tag == _TAG_R:
            parts.extend(t.text or "" for t in child.findall(_TAG_T))
    return "".join(parts)


def _shared_strings_path(zin):
    """통합문서의 공유 문자열 부품 경로. 없으면 None."""
    rp = "xl/_rels/workbook.xml.rels"
    try:
        for rel in _child_elements(etree.fromstring(zin.read(rp))):
            if (rel.get("Type") or "").endswith("/sharedStrings"):
                part = _rel_target_part(rp, rel)
                if part:
                    return part
    except Exception:
        log.warning("공유 문자열 관계를 읽지 못했습니다", exc_info=True)
    return "xl/sharedStrings.xml" if "xl/sharedStrings.xml" in zin.namelist() else None


def _shared_strings_of(path):
    """공유 문자열 목록(보이는 글자). 읽지 못하면 None — 부르는 쪽이 '값이 있다'로 본다(안전)."""
    try:
        with zipfile.ZipFile(path, "r") as zin:
            part = _shared_strings_path(zin)
            if not part or part not in zin.namelist():
                return None
            root = etree.fromstring(zin.read(part))
        return [_inline_text(si) for si in root if si.tag == _TAG_SI]
    except Exception:
        log.warning("공유 문자열을 읽지 못했습니다(빈 행 승격을 보수적으로): %s", path, exc_info=True)
        return None


class _SstIndex:
    """공유 문자열 칸의 번호 — 그 칸이 보이는 값이 있는지는 실제 글자로 판단한다."""
    __slots__ = ("idx",)

    def __init__(self, idx: str):
        self.idx = idx

    def text(self, sst) -> str:
        """그 글자. 공유 문자열을 읽지 못했으면 저장할 수 없다(값을 잃는다)."""
        if sst is None or not self.idx.isdigit() or int(self.idx) >= len(sst):
            raise explained(ValueError("문자열 데이터를 읽지 못해 수식을 저장할 수 없습니다. 원본 파일은 변경되지 않았습니다."))
        return sst[int(self.idx)]

    def shows_value(self, sst) -> bool:
        try:
            i = int(self.idx)
        except ValueError:
            return True
        if sst is None or not (0 <= i < len(sst)):
            return True                       # 모르면 값이 있다고 본다 — 승격하지 않는다
        return sst[i] != ""


def _promote_empty_cols_to_delete_py(
    patches: dict[str, str],
    delete_row_nums: set[int],
    path: str | None,
    sheet_name=None,
    insert_rows=None,
    promote_rows=True,
) -> tuple[dict[str, str], set[int], set[str]]:
    """
    1단계: 패치 적용 후 모든 셀이 빈값인 행 → delete_row_nums로 승격 (patches에서 제거)
    2단계: 값이 있었는데 이번 병합(행 삭제 포함)으로 모든 셀이 빈값이 된 열 → delete_col_letters 반환

    ★ promote_rows=False 면 1단계를 하지 않는다 — 앱의 저장은 늘 이렇게 부른다. 지울 행(받는 파일에만 있는 행)은
    부르는 쪽이 번호로 넘기므로(merge_build.deleted_rows), 여기서 더 찾은 '빈 행'은 **양쪽에 다 있는** 행이다.
    그 행을 지우면 아래 행이 한 줄씩 당겨져 화면이 약속한 결과와 달라졌다(행 순서 비교, 머리글 위 제목 행).

    ★ 1단계의 '빈값'은 **화면에 보이는 값**(수식이면 계산 결과)으로 판단한다.
    한쪽에만 있는 행을 지울 때, 그 행의 어떤 셀이 양쪽 모두 빈값이면 변경이 아니라
    '같음'이라 병합 준비에서 빠진다 → 패치가 안 붙는다. 그 셀이 마침 **결과가 빈
    수식**(`<f>…</f><v/>`)이면 수식 원문을 값으로 쳤을 때 '이 행엔 아직 내용이 있다'로
    읽혀 행 삭제 승격이 막히고, 나머지 열만 빈값으로 덮여 **빈 행**이 남았다.
    (실제 사례: Data_HelpPopUp_C.xlsx 의 TID 245102 — L열 `#Desc` 가 결과가 빈 VLOOKUP.)

    ★ 글자 칸도 **보이는 글자**로 본다. 공유 문자열(t="s")의 <v> 는 글자가 아니라 번호다.
    번호를 값으로 치면 빈 글자('')를 가리키는 칸 하나 때문에 승격이 막혀 빈 행이 남았다
    (실측: 44차 Data_EventMain_CS 의 ID 201003 행 — Q40 이 빈 글자 1176번). 인라인 문자열도
    서식 조각(<r><t>)까지 이어 본다. 공백 한 칸(' ')은 보이는 값이다(지금 규칙 그대로).

    2단계(열 삭제)는 그대로 수식 원문을 값으로 본다 — 지금 결과가 비어 있다고 해서
    수식이 든 열을 통째로 지우면 안 되기 때문이다.

    ★ 2단계는 **저장 전부터 값이 없던 열**을 고르지 않는다. 채우기 · 테두리만 있는 열(간트 막대, 빈 입력란,
    병합된 머리글의 나머지 칸)도 '빈 열' 로 쳐서, 아무 셀이나 하나만 병합해도 그 서식이 모두 사라졌다.

    ★ 2단계는 **새로 넣는 행(insert_rows)까지** 본다. 기존 행에서만 비었다고 열을
    지우면, 그 열에 값이 있는 새 행과 모순된다. 실제로 저장이 거부됐다 —
    모델은 "새 행은 그 값을 갖는다" 로 계산하는데(_expected_after 는 열을 비운 **뒤**
    새 행을 붙인다) 쓰기는 새 행을 붙인 **뒤** 열을 지워 그 값을 걷어냈다.
    원인은 순서가 아니라 판단이다 — 그 열은 애초에 '빈 열' 이 아니다.
    """
    if not path:
        return patches, delete_row_nums, set()

    try:
        with zipfile.ZipFile(path, "r") as zin:
            sheet_path = _resolve_sheet_path(zin, sheet_name)
            xml_data = zin.read(sheet_path)
        tree = etree.fromstring(xml_data)
        ns = _NS
        sheetdata = tree.find(f"{{{ns}}}sheetData")
        file_cells: dict[str, str] = {}
        file_disp: dict = {}
        file_row_refs: dict[int, set[str]] = defaultdict(set)
        if sheetdata is not None:
            for row_el in sheetdata:
                rn = int(row_el.get("r", 0))
                for c_el in row_el:
                    ref = c_el.get("r", "")
                    if not ref:
                        continue
                    v_el, f_el, is_el = _cell_parts(c_el)
                    shown = None
                    if v_el is not None and v_el.text:
                        disp = v_el.text
                        if c_el.get("t") == "s" and f_el is None:
                            shown = _SstIndex(v_el.text)   # 공유 문자열 — 번호가 아니라 그 글자
                    elif is_el is not None:
                        disp = _inline_text(is_el)
                    else:
                        disp = ""
                    # 채워 내린 수식(공유 수식)은 첫 칸에만 원문이 있다 — 원문이 없어도 수식 칸이다
                    val = "=" + (f_el.text or "") if f_el is not None else disp
                    file_cells[ref] = val
                    file_disp[ref] = disp if shown is None else shown
                    file_row_refs[rn].add(ref)
    except Exception:
        # 빈 열/행 감지 실패 → 승격 없이 진행(안전). 원인은 진단 로그로만 남긴다.
        log.warning("빈 열/행 감지 실패(승격 건너뜀): %s", path, exc_info=True)
        return patches, delete_row_nums, set()

    merged: dict[str, str] = {**file_cells, **patches}
    # 행이 비었는지 볼 때만 쓰는 '보이는 값' 시야 — 수식은 **계산 결과**로 본다.
    # (열 삭제 판정은 아래 merged 를 계속 쓴다 — 수식이 든 열은 지우지 않는다.)
    merged_disp: dict = {**file_disp, **patches}
    sst_cache: list = []

    def shows_value(ref) -> bool:
        d = merged_disp.get(ref, "")
        if isinstance(d, _SstIndex):
            if not sst_cache:
                sst_cache.append(_shared_strings_of(path))
            return d.shows_value(sst_cache[0])
        return d != ""

    new_patches = dict(patches)
    new_deletes = set(delete_row_nums)

    # ── 1단계: 빈 행 → 행 삭제 승격 ──────────────────────────────────────────
    patch_rows: dict[int, set[str]] = defaultdict(set)
    for ref in patches:
        m = _COL_RE.match(ref)
        if m:
            patch_rows[int(m.group(2))].add(ref)

    for row_num, patched_refs in (patch_rows.items() if promote_rows else ()):
        if row_num in new_deletes:
            continue
        # 이 행의 모든 패치값이 빈값인지 확인
        if any(merged.get(ref, "") != "" for ref in patched_refs):
            continue
        # 파일의 이 행에 패치 외 다른 값이 있는지 확인
        all_refs_in_row = file_row_refs.get(row_num, set())
        non_patched_refs = all_refs_in_row - patched_refs
        if any(shows_value(ref) for ref in non_patched_refs):
            continue
        # 행 전체가 빈값 → 행 삭제로 전환
        for ref in patched_refs:
            new_patches.pop(ref, None)
        new_deletes.add(row_num)

    # ── 2단계: 행 삭제 반영 후 빈 열 감지 ────────────────────────────────────
    col_vals: dict[str, list[str]] = defaultdict(list)
    for ref, val in merged.items():
        m = _COL_RE.match(ref)
        if not m:
            continue
        row_num = int(m.group(2))
        if row_num in new_deletes:
            continue
        col_vals[m.group(1)].append(val)

    # 새로 넣는 행이 값을 채우는 열은 '빈 열' 이 아니다.
    filled_by_inserts: set[str] = set()
    for cells in (insert_rows or ()):
        for cell in cells:
            if len(cell) >= 2 and (cell[1] or "") != "":
                filled_by_inserts.add(get_column_letter(cell[0] + 1))

    # 저장 전에 값이 있던 열(지우는 행의 값도 센다) — 원래 빈 열은 병합이 비운 것이 아니다.
    had_value = {m.group(1) for ref, val in file_cells.items() if val != "" and (m := _COL_RE.match(ref))}

    delete_col_letters: set[str] = set()
    for col_letter, vals in col_vals.items():
        if col_letter in filled_by_inserts or col_letter not in had_value:
            continue
        if all(v == "" for v in vals):
            delete_col_letters.add(col_letter)

    return new_patches, new_deletes, delete_col_letters


def _is_file_locked(path: str) -> bool:
    """다른 프로세스가 잡고 있어 쓸 수 없는 상태인지 — **파일을 만들지 않고** 확인한다.

    예전엔 open(path, "a") 였다. append 모드는 없는 경로에 **빈 파일을 만들어 버려서**,
    '잠겼는지 보기만' 하는 호출이 없던 파일을 생성하는 부작용이 있었다.
    없는 파일은 잠김이 아니다 — 실제 저장 단계에서 제대로 된 오류로 드러난다.
    """
    try:
        with open(path, "r+b"):
            return False
    except FileNotFoundError:
        return False
    except OSError:          # PermissionError·IOError 포함
        return True


def _trim_grid(grid) -> list:
    """뒤쪽 빈 칸·빈 행을 떼어 낸다 — 같은 내용이 다른 모양으로 읽히는 것을 막는다.

    로더는 파일에 <c> 가 없는 꼬리를 돌려주지 않는다. 그래서 "마지막 열을 비웠다" 같은
    저장은 기대 격자엔 빈 칸이 남고 실제 파일엔 없어서, 내용이 같은데도 다르다고 잡힌다.
    비교 전에 양쪽을 같은 모양으로 맞춘다(중간의 빈 칸은 그대로 — 그건 진짜 내용이다).
    """
    out = [list(r) for r in (grid or [])]
    for row in out:
        while row and (row[-1] or "") == "":
            row.pop()
    while out and not out[-1]:
        out.pop()
    return out


def _expected_after(before, patches, insert_rows=None,
                    delete_row_nums=None, delete_col_letters=None, append_at=None) -> list:
    """저장 뒤 시트가 어떤 모습이어야 하는지 — **되읽었을 때 보일 값**으로 계산한다.

    _patch_sheet_xml 의 순서를 그대로 흉내 낸다: 덮어쓰기(저장 전 좌표) → 행 삭제
    (아래가 위로 당겨짐) → 열 삭제 → 신규 행 꼬리 추가.

    병합 값은 언제나 값으로 쓰인다('=' 로 시작하는 글자도 글자 그대로) — 되읽으면 그 글자다.

    새 행은 **값이 있는 마지막 행 다음**에 붙는다(_append_rows). 끝에 남은 빈 행 뒤로 세면 멀쩡한 저장이
    '행 수가 다릅니다' 로 막혔다. append_at 은 실제로 붙인 첫 행 번호다 — 결과가 빈 수식 행처럼 값으로는
    보이지 않지만 파일에는 내용이 있는 행 뒤에 붙은 자리를 맞춘다.
    """
    grid = [list(r) for r in (before or [])]

    for ref, val in (patches or {}).items():
        m = _COL_RE.match(ref)
        if not m:
            continue
        r = int(m.group(2)) - 1
        c = column_index_from_string(m.group(1)) - 1
        if r < 0 or c < 0:
            continue
        while len(grid) <= r:
            grid.append([])
        row = grid[r]
        while len(row) <= c:
            row.append("")
        row[c] = val or ""

    dead = {n - 1 for n in (delete_row_nums or ())}
    grid = [row for i, row in enumerate(grid) if i not in dead]

    max_width = max(map(len, grid), default=0) if delete_col_letters else 0
    for letter in (delete_col_letters or ()):
        c = column_index_from_string(letter) - 1
        if c >= max_width:
            continue
        for row in grid:
            if 0 <= c < len(row):
                row[c] = ""

    if insert_rows:
        while grid and not any(grid[-1]):
            grid.pop()
        while len(grid) < (append_at or 0) - 1:
            grid.append([])
    for cells in (insert_rows or []):
        width = max((t[0] for t in cells), default=-1) + 1
        row = [""] * width
        for t in cells:
            c, val = t[0], t[1]
            if 0 <= c < width:
                row[c] = val or ""
        grid.append(row)

    return grid


def _grid_mismatches(after, expected, limit: int = 5) -> list:
    """기대 격자와 실제 격자를 전수 대조 — 어긋난 곳을 사람이 읽을 문장으로."""
    a = _trim_grid(after)
    e = _trim_grid(expected)
    bad = []
    if len(a) != len(e):
        bad.append(f"행 수가 다릅니다. 예상 {len(e):,}행, 결과 {len(a):,}행")
    for r in range(max(len(a), len(e))):
        ar = a[r] if r < len(a) else []
        er = e[r] if r < len(e) else []
        for c in range(max(len(ar), len(er))):
            av = ar[c] if c < len(ar) else ""
            ev = er[c] if c < len(er) else ""
            if av != ev:
                bad.append(f"{_cell_ref(r, c)}: 예상 {ev!r}, 결과 {av!r}")
                if len(bad) >= limit:
                    return bad
    return bad


def _patch_mismatches(rows, patches: dict, delete_row_nums=None,
                      limit: int = 5) -> list:
    """덮어쓴 셀이 의도한 값으로 들어갔는지 — 좌표를 짚어 주는 정밀 검사.

    ★ 행을 지우는 저장에서는 **자리가 밀린다**. _renumber_after_delete 가 VBA .Delete
    처럼 삭제된 행 아래를 위로 당기므로, 패치 좌표(저장 전 기준)를 그대로 보면 한 칸
    아래 행의 값과 비교하게 된다 — 멀쩡한 저장이 '검증 실패'로 막혔다(실사용 신고).
    그래서 삭제된 행 수만큼 행 번호를 당겨서 본다. 지워진 행 자체의 패치는 건너뛴다.

    '=' 로 시작하는 값도 글자로 쓰이므로 그대로 대조한다(예전엔 수식으로 써서 건너뛰었다).
    """
    targets = dict(patches or {})
    if not targets:
        return []
    deleted = sorted(delete_row_nums or ())
    bad = []
    for ref, expect in targets.items():
        m = _COL_RE.match(ref)
        if not m:
            continue
        col_letters, row_num = m.group(1), int(m.group(2))
        if row_num in (delete_row_nums or ()):
            continue                       # 통째로 지워진 행 — 확인할 자리가 없다
        shift = sum(1 for d in deleted if d < row_num)
        r, c = row_num - 1 - shift, column_index_from_string(col_letters) - 1
        got = rows[r][c] if (0 <= r < len(rows) and 0 <= c < len(rows[r])) else ""
        if got != expect:
            bad.append(f"{ref}: 예상 {expect!r}, 결과 {got!r}")
        if len(bad) >= limit:
            break
    return bad


def _rel_target_part(rels_path: str, rel) -> str | None:
    """그 관계가 가리키는 패키지 안 부품 경로. 바깥을 가리키면 None.

    Target 은 그 .rels 가 지키는 폴더 기준의 상대 경로다
    (xl/_rels/workbook.xml.rels 의 "calcChain.xml" → xl/calcChain.xml).
    """
    if rel.get("TargetMode") == "External":
        return None
    tgt = (rel.get("Target") or "").strip()
    if not tgt or "://" in tgt:
        return None
    if tgt.startswith("/"):
        return tgt.lstrip("/")
    base = posixpath.dirname(posixpath.dirname(rels_path))   # xl/_rels/a.rels → xl
    return posixpath.normpath(posixpath.join(base, tgt)).replace("\\", "/")


def _child_elements(root) -> list:
    """주석·처리 지시를 뺀 자식 요소만 — lxml 은 주석도 자식으로 돌려준다."""
    return [el for el in root if isinstance(el.tag, str)]


def _strip_dangling_refs(name: str, data: bytes, dropped: set) -> bytes:
    """뺀 부품을 가리키는 선언([Content_Types].xml)·관계(*.rels)를 걷어낸다.

    calcChain.xml 을 빼는 것 자체는 맞다 — 값을 고치면 계산 순서 캐시는 무효가 되고,
    Excel 이 다음에 열 때 다시 만든다. 빠져 있던 건 **참조 정리** 하나뿐이었다.
    """
    if not dropped:
        return data
    if name == "[Content_Types].xml":
        want = "Override"

        def hit(el):
            return (el.get("PartName") or "").lstrip("/") in dropped
    elif name.endswith(".rels"):
        want = "Relationship"

        def hit(el):
            return _rel_target_part(name, el) in dropped
    else:
        return data

    root = etree.fromstring(data)
    gone = [el for el in _child_elements(root)
            if etree.QName(el).localname == want and hit(el)]
    if not gone:
        return data
    for el in gone:
        root.remove(el)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8",
                          standalone=True)


def _package_mismatches(path: str, limit: int = 5) -> list:
    """패키지 안에 **없는 부품**을 가리키는 선언·관계를 찾는다.

    값 대조로는 이걸 못 잡는다. 셀은 전부 맞는데 열 때마다 Excel 이 복구 창을 띄우는
    파일이 실제로 사용자에게 나갔다 — 저장이 calcChain.xml 을 빼면서 그것을 가리키는
    Content_Types Override 와 workbook 관계를 남겼기 때문이다. 값만 보는 검증은 그
    파일을 그대로 통과시켰다. 그래서 여기서 **구조**를 본다.
    """
    bad = []
    with zipfile.ZipFile(path) as zf:
        names = set(zf.namelist())
        try:
            ct = zf.read("[Content_Types].xml")
        except KeyError:
            return ["[Content_Types].xml이 없습니다. 파일이 손상되었습니다."]
        for el in _child_elements(etree.fromstring(ct)):
            if etree.QName(el).localname != "Override":
                continue
            part = (el.get("PartName") or "").lstrip("/")
            if part and part not in names:
                bad.append(f"[Content_Types].xml 이 없는 부품을 선언합니다: {part}")
        for rels in sorted(n for n in names if n.endswith(".rels")):
            for el in _child_elements(etree.fromstring(zf.read(rels))):
                if etree.QName(el).localname != "Relationship":
                    continue
                part = _rel_target_part(rels, el)
                if part and part not in names:
                    bad.append(
                        f"{rels} 의 {el.get('Id')} 가 없는 부품을 가리킵니다: {part}")
    return bad[:limit]


def _formula_mismatches_py(path: str, limit: int = 5) -> list:
    """저장한 파일의 수식이 성립하는가 — 공유 수식 그룹과 수식 ref 범위.

    값 대조로는 못 잡는다. 셀 값은 <v> 에 그대로 있어 전부 일치하는데, Excel 은
    열면서 "내용에 문제가 있습니다" 복구 창을 띄운다. 실제로 그런 파일 둘이 사용자에게
    나갔다(Data_MiniGameRoulette_CS.xlsx, Data_TextUITable_CS.xlsm).
    """
    bad = []
    with zipfile.ZipFile(path) as zf:
        sheets = sorted(n for n in zf.namelist()
                        if n.startswith("xl/worksheets/") and n.endswith(".xml"))
        for sp in sheets:
            root = etree.fromstring(zf.read(sp))
            sd = root.find(_TAG_SHEETDATA)
            if sd is None:
                continue
            masters, members = {}, {}
            for c_el in sd.iter(_TAG_C):
                f_el = c_el.find(_TAG_F)
                if f_el is None:
                    continue
                own = c_el.get("r", "")
                # 공유가 아닌 수식(배열 등)의 ref 는 **자기 셀을 담아야** 한다.
                if f_el.get("t") != "shared":
                    rng = f_el.get("ref")
                    if rng and not _ref_in(own, rng):
                        bad.append(f"{sp}: {own} 의 "
                                   f"{f_el.get('t') or '수식'} ref={rng} 가 "
                                   f"자기 셀을 담지 못합니다")
                        if len(bad) >= limit:
                            return bad[:limit]
                    continue
                si = f_el.get("si")
                members.setdefault(si, []).append(own)
                if f_el.get("ref"):
                    if si in masters:
                        bad.append(f"{sp}: 공유수식 si={si} 의 주인이 둘입니다"
                                   f" ({masters[si][0]}, {own})")
                    masters[si] = (own, f_el.get("ref"), (f_el.text or "").strip())
            for si, refs in members.items():
                if si not in masters:
                    bad.append(f"{sp}: 공유수식 si={si} 에 주인이 없습니다"
                               f" (추종자 {len(refs)}개, 예: {refs[0]})")
                    continue
                own, rng, body = masters[si]
                if not body:
                    bad.append(f"{sp}: 공유수식 si={si} 주인 {own} 의 수식이 비었습니다")
                outside = [r for r in refs if not _ref_in(r, rng)]
                if outside:
                    who = "주인" if own in outside else "추종자"
                    bad.append(f"{sp}: 공유수식 si={si} 의 ref={rng} 가 "
                               f"{who} {outside[0]} 을(를) 담지 못합니다")
                if len(bad) >= limit:
                    return bad[:limit]
    return bad[:limit]


def _self_referencing(path: str, self_sheet=None) -> set:
    """자기 셀을 가리키는 수식이 든 셀들 — 순환 참조.

    본문이 있는 수식(주인·일반)만 본다. 추종자는 본문이 없어 주인에서 유도해야 하는데,
    그 유도까지 돌리면 큰 시트에서 저장이 눈에 띄게 느려진다. 신고된 사고
    ('B3: =B2+1' 이 행 삭제로 B2 로 당겨져 '=B2+1' 순환)는 일반 수식이라 여기에 걸린다.

    판정은 **자기 셀**을 품는 참조가 있는가다. 자기 '행' 으로 보면 안 된다 — 같은 행의
    옆 칸을 쓰는 수식('UITable.'&A36 이 D36 에 있는 꼴)이 실제 데이터에 흔해서, 그렇게
    보면 멀쩡한 저장이 줄줄이 막힌다(실측으로 걸렀다).
    """
    out = set()
    with zipfile.ZipFile(path) as zf:
        # 자기 셀인지는 **그 수식이 든 시트**의 이름으로 가린다. 고친 시트(self_sheet) 이름으로 모든 시트를
        # 보면, 다른 시트 Calc!B3 의 'Data!B3'(행을 당긴 정상 참조)을 자기 셀로 오판해 저장이 통째로
        # 막혔다(검수 보완 F5). 이름을 못 읽으면 접두 없는 참조만 자기 시트로 본다.
        name_of = {part: name for name, part in _worksheet_parts(zf)}
        sheets = _workbook_sheet_names(zf)
        for sp in sorted(n for n in zf.namelist()
                         if n.startswith("xl/worksheets/") and n.endswith(".xml")):
            sd = etree.fromstring(zf.read(sp)).find(_TAG_SHEETDATA)
            if sd is None:
                continue
            here = name_of.get(sp)
            for c_el in sd.iter(_TAG_C):
                f_el = c_el.find(_TAG_F)
                if f_el is None:
                    continue
                body = (f_el.text or "").strip()
                own = c_el.get("r", "")
                if not body or _ref_parts(own) is None:
                    continue
                if any(tok[0] == "ref"
                       and _prefix_targets_self(tok[1], here)
                       and _ref_covers(tok[2], own)
                       for tok in _formula_tokens(body, sheets)):
                    out.add(f"{sp}!{own}")
    return out


def _new_circular_formulas(before_path, after_path, self_sheet, limit: int = 5) -> list:
    """저장 전엔 없던 순환 참조가 생겼나.

    행을 지우면 엑셀은 수식도 함께 고쳐 준다. 우리가 그걸 빠뜨리면 'B3: =B2+1' 이
    B2 로 당겨지며 자기 자신을 가리키게 된다 — 값 대조로는 안 잡힌다(캐시 값은 그대로다).

    **이미 있던** 순환은 건드리지 않는다. 성한 파일만 들어온다고 가정하면 안 된다 —
    실제 데이터에도 과거 편집이 남긴 #REF! 가 7천 셀 넘게 들어 있다.
    """
    try:
        before = _self_referencing(before_path, self_sheet)
    except Exception:
        log.warning("저장 전 순환 참조를 읽지 못해 검사를 건너뜁니다", exc_info=True)
        return []
    fresh = sorted(_self_referencing(after_path, self_sheet) - before)
    return [f"{ref} 의 수식이 자기 셀을 가리킵니다(순환 참조)" for ref in fresh[:limit]]


def _sheet_order_mismatches_py(path: str, limit: int = 5) -> list:
    """행·셀이 번호 순서대로, 겹치지 않게 들어 있는가.

    엑셀은 sheetData 안의 <row> 가 오름차순이고 번호가 겹치지 않기를 요구한다. 행 안의
    <c> 도 마찬가지다. 어기면 "내용에 문제가 있습니다" 복구 창이 뜬다.

    값 대조로는 못 잡는다 — 로더는 번호로 격자를 채우므로 순서가 어긋나도 같은 값이
    나온다. 실제로 행 삽입이 빈 <row> 와 번호가 겹쳐 이 상태로 저장된 적이 있다.
    """
    bad = []
    with zipfile.ZipFile(path) as zf:
        for sp in sorted(n for n in zf.namelist()
                         if n.startswith("xl/worksheets/") and n.endswith(".xml")):
            sd = etree.fromstring(zf.read(sp)).find(_TAG_SHEETDATA)
            if sd is None:
                continue
            prev, seen = 0, set()
            for row_el in sd:
                try:
                    rn = int(row_el.get("r", 0))
                except (TypeError, ValueError):
                    continue
                if rn in seen:
                    bad.append(f"{sp}: {rn}행이 두 번 들어 있습니다")
                elif rn <= prev:
                    bad.append(f"{sp}: 행 순서가 뒤집혔습니다({prev} → {rn})")
                seen.add(rn)
                prev = rn
                pc, cols = 0, set()
                for c_el in row_el:
                    m = _COL_RE.match(c_el.get("r", ""))
                    if not m:
                        continue
                    ci = column_index_from_string(m.group(1))
                    if int(m.group(2)) != rn:
                        bad.append(f"{sp}: {c_el.get('r')} 가 {rn}행 안에 있습니다")
                    elif ci in cols:
                        bad.append(f"{sp}: {c_el.get('r')} 가 두 번 들어 있습니다")
                    elif ci <= pc:
                        bad.append(f"{sp}: {rn}행의 셀 순서가 뒤집혔습니다"
                                   f"({c_el.get('r')})")
                    cols.add(ci)
                    pc = ci
                if len(bad) >= limit:
                    return bad[:limit]
    return bad[:limit]


# ── S1 native fast paths (design memo v4 section 3). The *_py functions above are the
# unchanged oracles; these wrappers keep the public names and positional signatures and
# add only native_scope=None. Native answers CLEAN / NOT_SURE (N2, N3) or the small
# promotion lists (N1); on NOT_SURE, a wrapper I/O error or a counted native failure in
# auto the oracle runs from the start. Mode checks and dispatch sit outside every I/O
# handler, so NativeRequiredError (modes 1 / strict) always propagates (R3-02).

def _native_scope(native_scope, label):
    return native_scope if native_scope is not None else native.Scope.standalone(label)


def _status_code(result):
    """A scan's result is None (CLEAN) or its NOT_SURE rule code."""
    return result


def _scan_members(op, native_name, oracle, path, limit, native_scope):
    scope = _native_scope(native_scope, op)
    if not scope.native_enabled():                          # mode 0
        scope.bypass(op, "off")
        return oracle(path, limit)
    if not isinstance(limit, int) or limit <= 0:            # R3-04: oracle stop points
        scope.bypass(op, "limit_nonpositive")
        return oracle(path, limit)
    try:                                                    # I/O only: open + list
        zf = zipfile.ZipFile(path)
        names = sorted(n for n in zf.namelist()
                       if n.startswith("xl/worksheets/") and n.endswith(".xml"))
    except Exception:
        scope.bypass(op, "io")
        return oracle(path, limit)                          # the oracle replays the error
    with zf:
        for sp in names:
            try:                                            # I/O only: one member
                data = zf.read(sp)
            except Exception:
                scope.bypass(op, "io")
                return oracle(path, limit)
            # one dispatch per member: one attempt and one terminal outcome (memo 2.2)
            status = scope.dispatch(op, native_name, data, refusal=_status_code)
            if status is native.FALLBACK:
                return oracle(path, limit)
    return []                                               # every sheet CLEAN


def _sheet_order_mismatches(path: str, limit: int = 5, *, native_scope=None) -> list:
    """N2 — 행·셀 순서 검사. 결과는 _sheet_order_mismatches_py 와 같다."""
    return _scan_members("order_scan", "order_scan", _sheet_order_mismatches_py,
                         path, limit, native_scope)


def _formula_mismatches(path: str, limit: int = 5, *, native_scope=None) -> list:
    """N3 — 수식 검사. 결과는 _formula_mismatches_py 와 같다."""
    return _scan_members("formula_scan", "formula_scan", _formula_mismatches_py,
                         path, limit, native_scope)


def _promote_native(mod, data, patches, delete_row_nums, path):
    """N1 marshaling (inside the attempt): exact types only, anything else NOT_SURE."""
    if type(patches) is not dict:
        raise native.NativeRefused("N1.patches_type")
    items = []
    for k, v in patches.items():
        if type(k) is not str or not isinstance(v, str):      # 오류 칸의 글자(ErrorText)도 글자다
            raise native.NativeRefused("N1.patch_type")
        if not k.isascii():
            # V4-02: CELL refs are ASCII; anything else (e.g. a lone surrogate, which cannot
            # become a Rust string) is NOT_SURE before the conversion
            raise native.NativeRefused("N1.patch_ref")
        items.append((k, v == ""))
    dels = []
    for d in delete_row_nums:
        if type(d) is not int or not -(1 << 63) <= d < (1 << 63):
            raise native.NativeRefused("N1.delete_type")
        dels.append(d)

    def empty_sst():
        # 공유 문자열 칸만 남은 행이 있을 때만 불린다. 못 읽으면 빈 목록 — 모든 번호가 '값이 있다'
        # 가 되어 승격하지 않는다(_SstIndex.shows_value 와 같다).
        return [i for i, text in enumerate(_shared_strings_of(path) or ()) if text == ""]
    return mod.promote_scan(data, items, dels, empty_sst)


def _promote_empty_cols_to_delete(
    patches: dict[str, str],
    delete_row_nums: set[int],
    path: str | None,
    sheet_name=None,
    insert_rows=None,
    *,
    promote_rows=True,
    native_scope=None,
) -> tuple[dict[str, str], set[int], set[str]]:
    """N1 — 빈 행 승격·빈 열 감지. 결과는 _promote_empty_cols_to_delete_py 와 같다."""
    if not path:
        return patches, delete_row_nums, set()

    def oracle():
        return _promote_empty_cols_to_delete_py(patches, delete_row_nums, path, sheet_name,
                                                insert_rows, promote_rows)
    scope = _native_scope(native_scope, "promote")
    if not scope.native_enabled():
        scope.bypass("promote", "off")
        return oracle()
    try:                                                    # I/O only
        with zipfile.ZipFile(path, "r") as zin:
            xml_data = zin.read(_resolve_sheet_path(zin, sheet_name))
    except Exception:
        scope.bypass("promote", "io")
        return oracle()                                     # logs and returns as today
    res = scope.dispatch("promote", _promote_native, xml_data, patches, delete_row_nums, path,
                         refusal=lambda r: r[0])
    if res is native.FALLBACK:
        return oracle()
    _code, pop_idx, add_rows, empty_cols = res
    if add_rows and not promote_rows:
        return oracle()              # 네이티브는 늘 승격까지 한다 — 승격한 행이 없을 때만 결과가 같다
    keys = list(patches)
    new_patches = dict(patches)
    for i in pop_idx:
        new_patches.pop(keys[i], None)
    new_deletes = set(delete_row_nums)
    new_deletes.update(add_rows)
    # 새로 넣는 행이 값을 채우는 열은 '빈 열' 이 아니다(원본 146-157행과 같은 계산).
    filled_by_inserts: set[str] = set()
    for cells in (insert_rows or ()):
        for cell in cells:
            if len(cell) >= 2 and (cell[1] or "") != "":
                filled_by_inserts.add(get_column_letter(cell[0] + 1))
    delete_col_letters = {c for c in empty_cols if c not in filled_by_inserts}
    return new_patches, new_deletes, delete_col_letters


def _verify_saved(tmp_path: str, before, patches: dict, insert_rows=None,
                  delete_row_nums=None, delete_col_letters=None,
                  sheet_name=None, base_path=None, self_sheet=None, *,
                  native_scope=None, append_at=None) -> None:
    """갓 쓴 임시 파일을 되읽어 **화면이 약속한 결과 전체**와 대조. 다르면 예외.

    '쓰고 나서 확인'이 아니라 **'확인하고 나서 바꾼다'** — 원본을 교체하기 전에 본다.
    읽기는 비교에 쓰는 로더 그대로라, 사용자가 다음에 열었을 때 보게 될 글자를 그대로
    본다(예전 _is_numeric 버그처럼 XML 은 멀쩡한데 값이 달라 보이는 경우까지 잡힌다).

    세 단계로 본다.
      0. **파일 구조** — 없는 부품을 가리키는 선언·관계(_package_mismatches),
         그리고 성립하지 않는 수식(_formula_mismatches).
      1. 덮어쓴 셀 — 좌표를 짚어 주는 정밀 검사(_patch_mismatches).
      2. **시트 전체** — 기대 격자와 전수 대조(_grid_mismatches).

    0 이 필요한 이유: 1·2 는 **값만** 본다. 그래서 셀은 전부 맞는데 Excel 이 열 때마다
    복구 창을 띄우는 파일을 그대로 통과시켰다(실사용 신고 — calcChain.xml 을 빼면서
    참조를 남겼다). 값이 맞다고 파일이 멀쩡한 건 아니다.

    2 가 필요한 이유: 1 은 **자기가 쓴 셀만** 본다. 그래서 '지웠어야 할 행이 빈 행으로
    살아남은' 경우(실사용 신고, v206)나 건드리지 않기로 한 셀이 바뀐 경우를 못 잡는다.
    앞으로 열 매칭이 들어오면 '엉뚱한 열에 썼다'도 1 로는 잡히지 않는다 — 의도한 자리에
    의도한 값을 썼으니 통과한다. 그 구멍을 2 가 막는다.

    before 가 None 이면(원본을 못 읽었다) 2 는 건너뛴다 — 확인 수단이 없다고 멀쩡한
    저장을 막지는 않는다. 1 은 그대로 돈다.
    """
    bad = (_package_mismatches(tmp_path)
           or _sheet_order_mismatches(tmp_path, native_scope=native_scope)
           or _formula_mismatches(tmp_path, native_scope=native_scope))
    if not bad and delete_row_nums and base_path:
        bad = _new_circular_formulas(base_path, tmp_path, self_sheet)
    if not bad:
        # 순환 import 방지 — 저장 시점에만 필요. 검증의 "후" 읽기는 파이썬 경로만 쓴다
        # (읽기 설계 v2 7.4: 네이티브 로더도, 네이티브가 넣은 캐시 항목도 쓰지 않는다).
        from .loaders import load_pairs_same_way, load_values_any, python_only_reads

        def compare(before, after):
            found = _patch_mismatches(after, patches, delete_row_nums)
            if not found and before is not None:
                found = _grid_mismatches(
                    after,
                    _expected_after(before, patches, insert_rows,
                                    delete_row_nums, delete_col_letters, append_at))
            return found
        with python_only_reads():
            after = load_values_any(tmp_path, sheet_name=sheet_name)
        bad = compare(before, after)
        if bad and before is not None and base_path:
            # 저장 전과 뒤가 다른 읽기 도구로 읽히면 날짜의 글자가 달라진다 — 같은 도구로 읽어도 다를 때만
            # 잘못 쓴 것이다.
            if any(not compare(*pair) for pair in load_pairs_same_way(base_path, tmp_path, sheet_name)):
                bad = []
    if bad:
        raise explained(ValueError(
            "저장 결과를 확인하는 중 오류가 발견되어 저장을 중단했습니다. 원본 파일은 변경되지 않았습니다." + \
            chr(10) + chr(10).join(bad)))


def _before_values(path: str, sheet_name):
    """저장 전 원본 값 격자 — 전수 대조의 기준. 못 읽으면 None(대조를 건너뛴다).

    원본은 os.replace 전까지 그대로이므로 언제 읽어도 같다. 보통은 방금 비교하며 읽은
    것이 값 캐시에 남아 있어 공짜에 가깝다(캐시 열쇠 = 경로·mtime·시트).
    """
    try:
        # 읽기 설계 v2 7.4: "전" 격자도 파이썬 경로로만 읽는다 — 네이티브가 넣은 캐시
        # 항목을 기준으로 삼으면 같은 잘못을 쓴 저장을 통과시킬 수 있다.
        from .loaders import load_values_any, python_only_reads
        with python_only_reads():
            return load_values_any(path, sheet_name=sheet_name)
    except native.NativeRequiredError:
        raise
    except Exception:
        log.warning("저장 전 원본을 읽지 못해 전수 대조를 건너뜁니다: %s",
                    path, exc_info=True)
        return None


def _write_patches_to_file(
    path_base: str,
    patches: dict[str, str],
    insert_rows: list[list[tuple]] | None = None,
    delete_row_nums: set[int] | None = None,
    delete_col_letters: set[str] | None = None,
    sheet_name=None,
    src_path=None,
    src_sheet_name=None,
    patch_style_src=None,
    out_path=None,
    *,
    native_scope=None,
    allow_ref_breaks: bool = True,
    info: dict | None = None,
    expect: dict | None = None,
    formulas=None,
) -> None:
    """
    patches            : {cell_ref: value}          — 기존 셀 덮어쓰기
    insert_rows        : [[(col_idx, value[, src_ref]), ...]]  — 파일 끝에 새 행 추가
    delete_row_nums    : {1-based row number}        — 해당 <row> 요소 자체 삭제
    delete_col_letters : {'A', 'B', ...}             — 해당 열의 모든 <c> 삭제
    src_path           : 서식을 읽어올 소스 xlsx 경로 (None이면 서식 병합 안 함).
                         **여러 소스**면 {태그: (경로, 시트)} — 그때 서식 좌표는 (태그, 좌표).
                         3파일 병합에서 왼쪽·오른쪽 값을 한 번에 쓸 때 쓴다.
    src_sheet_name     : 소스 시트 이름
    patch_style_src    : {target_ref: source_ref}    — 덮어쓰기 셀의 소스 서식 좌표
    out_path           : 결과를 쓸 파일. None 이면 path_base 를 그 자리에서 고친다.
                         주면 path_base 는 **읽기만** 한다(P4V 병합의 기준 %b → 결과 %r).
    native_scope       : 네이티브 집계 단위(저장 하나, native.Scope). None 이면 이 호출이 만든다.
    allow_ref_breaks   : False 면 행 삭제로 수식이 **새로** #REF! 가 될 때 쓰지 않고
                         RefBreaksError 를 낸다(화면이 사용자에게 물은 뒤 True 로 다시 부른다).
                         행 삭제에 맞춰 범위를 옮기지 못하는 차트 · 피벗 원본 · 스파크라인이 있을 때와 새 행의 값이
                         배열 수식의 재계산으로 사라질 때도 같다.
    info               : 주면 {"recalc": 통합문서에 수식이 있어 열 때 다시 계산하게 했나,
                         "ref_breaks": [새 #REF! 수식], "unmoved": {옮기지 못한 범위}, "array_cells": [배열 수식이
                         다시 계산할 자리에 붙은 새 행의 칸]} 를 채운다(3파일은 시트마다 누적).
                         "saved_stat" 은 바꾼 직후 대상의 (수정 시각, 크기).
    expect             : {경로: 비교할 때의 (수정 시각, 크기)}. 바꾸기 직전에 다르면 쓰지 않고
                         FileChangedError 를 낸다(replace_file).
    formulas           : '수식 포함' 저장에서 수식이 들어갈 칸(FormulaSlots). 수식은 모든 시트를 쓴 뒤에
                         formula_merge.finish 가 적으므로 여기서는 자리만 지킨다. info["moved"] 에
                         {시트: (지운 행 번호들, [새 행 번호])} 가 남는다.

    행을 지우면 그 시트의 병합 칸·조건부 서식·유효성·링크·필터·메모·그림·표도 함께 당긴다(row_shift).
    행을 지우면 **다른 시트**의 수식·조건부 서식·유효성 중 이 시트를 이름으로 가리키는 것('Data'!A5 · Data!A5)과
    통합문서 이름 정의(definedNames)도 Excel 처럼 고친다. 통합문서에 수식이 있으면
    workbook.xml 의 calcPr 에 fullCalcOnLoad="1" 을 둔다 — 값을 바꾸면 수식 캐시(<v>)가 낡는데
    calcChain 을 빼는 것만으로는 Excel 이 다시 계산하지 않아 옛 결과가 보였다.
    """
    from . import value_types            # 이 모듈의 도우미를 쓰므로 여기서 읽는다
    native_scope = _native_scope(native_scope, "write")
    target = out_path or path_base
    if _is_file_locked(target):
        # 이유를 단정하지 않는다 — 열려 있을 수도, 읽기 전용일 수도 있다.
        raise PermissionError(f"파일을 저장할 수 없습니다.\n{target}")

    _check_text_lengths(patches, insert_rows)
    tmp = temp_beside(target, ".tmp_merge")
    try:
        with zipfile.ZipFile(path_base, "r") as zin, \
             zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            sheet_path = _resolve_sheet_path(zin, sheet_name)
            # 시트를 해결하지 못하면 패치가 조용히 유실된다 — 데이터 손실 대신 오류로 노출.
            if sheet_path not in zin.namelist():
                raise explained(ValueError(f"워크시트를 찾을 수 없습니다: {sheet_path}"))

            # 시트 이름은 **루프 밖에서** 한 번만 읽는다. 아래 루프 안에서 읽으면
            # zipfile 이 'Bad magic number for file header' 로 깨진다(멤버를 훑는
            # 도중에 다른 멤버를 읽는 탓). 조용히 None 이 되어 자기 시트를 이름으로
            # 가리키는 수식이 통째로 안 고쳐졌다 — 정답지 대조로 잡았다.
            self_sheet = _sheet_name_for_path(zin, sheet_path)
            # 3D 참조(Data:Data2!C8)의 첫 시트인지 가리려면 통합문서의 시트 이름이 있어야 한다 — 이름 정의 ·
            # LET 변수(MyStart:Data!C10)를 시트로 오인하면 범위 끝을 당기지 않았다(검수 보완 3회차 F5).
            sheets = _workbook_sheet_names(zin)

            # 값 종류 — 소스 칸을 읽어 원래 종류 그대로 쓴다. 서식 pre-pass 가 새 행의 소스
            # 좌표를 대상 서식 번호로 바꾸므로 **그 전에** 읽는다.
            source_cells = _SourceCells(native_scope)
            patch_kinds, insert_kinds = _prepare_source_kinds(
                src_path, src_sheet_name, patch_style_src, insert_rows,
                target_1904=_workbook_is_1904(zin), source_cells=source_cells)
            slots = formulas or _NO_FORMULAS
            patch_kinds.update((ref, _HELD) for ref in slots.hold if patches.get(ref) == "")
            for cols, kinds in zip(slots.hold_new, insert_kinds):
                kinds.update(dict.fromkeys(cols, _HELD))
            tables = row_shift.read_tables(zin, sheet_path)
            totals = row_shift.total_refs(tables) - slots.keep       # 같은 수식을 그대로 두는 요약 행은 표도 그대로다
            bodies = row_shift.body_rows(tables)
            for ref in (row_shift.header_refs(tables) | totals) & patches.keys():
                # 표의 머리글과 요약 행은 글자여야 한다 — 숫자 칸이면 Excel 이 열지 못한다(Excel 도 요약 행에
                # 입력한 숫자 · 날짜 · 참거짓을 글자로 저장한다. 실제 Excel 로 확인).
                patch_kinds[ref] = ("s", None)
            loose = value_types.loose_values(src_path, src_sheet_name, patch_style_src, insert_rows)
            # 서식 병합 pre-pass — 실패해도 값 병합은 그대로 진행 (내부 try/except).
            patch_styles, new_styles_bytes, insert_rows = _prepare_style_merge(
                zin, sheet_path, src_path, src_sheet_name,
                patch_style_src, insert_rows, source_cells)

            typer = None
            if loose is not None:
                styles_xml = new_styles_bytes or (
                    zin.read("xl/styles.xml") if "xl/styles.xml" in zin.namelist() else None)
                typer = value_types.LooseTyper(loose, styles_xml, _workbook_is_1904(zin),
                                               lambda: _shared_strings_of(path_base))

            # 뺄 부품을 **먼저** 정한다 — 참조를 걷어내려면 쓰기 전에 알아야 한다.
            # ([Content_Types].xml 은 보통 zip 맨 앞이라 calcChain 보다 먼저 지나간다.)
            dropped = {n for n in zin.namelist() if n in _DROP_PARTS}

            # 고칠 부품을 **먼저** 만든다 — 대상 시트, 그 시트를 가리키는 다른 시트, workbook.xml.
            # workbook.xml 은 보통 시트보다 앞에 오는데, 거기 쓸 내용(이름 정의 · 다시 계산)이
            # 대상 시트를 고친 결과에 달렸다.
            tinfo: dict = {}
            replaced = {sheet_path: _patch_sheet_xml(
                zin.read(sheet_path), patches,
                insert_rows or [], delete_row_nums or set(),
                delete_col_letters or set(),
                patch_styles,
                self_sheet,
                patch_kinds=patch_kinds,
                insert_kinds=insert_kinds,
                out=tinfo,
                sheets=sheets,
                typer=typer,
                watch=totals,
                keep=slots.keep,
            )}
            if typer is not None and typer.modified:
                new_styles_bytes = typer.styles_bytes()
            deleted = tinfo.get("deleted") or set()
            shifted = tinfo.get("shifted") or {}
            added = tinfo.get("added") or []
            if deleted:
                # 이 시트의 메모·그림 부품도 같은 행 삭제에 맞춘다.
                replaced.update(row_shift.shift_related(
                    zin, sheet_path, deleted, tinfo["heights"], shifted.get("controls") or {}))
            table_refs, names = None, {}
            if tables:
                parts, gone, new_sheet, refs, names = row_shift.edit_tables(
                    zin, tables, replaced[sheet_path], deleted, added, tinfo.get("blocks") or [],
                    patches, delete_col_letters or set(), tinfo.get("written"))
                replaced.update(parts)
                dropped |= gone
                if new_sheet is not None:
                    replaced[sheet_path] = new_sheet
                table_refs = row_shift.TableRefs(refs, sheets) if refs else None
            if deleted and self_sheet:
                row_shift.shift_table_formulas(zin, replaced, dropped, deleted, self_sheet, sheets, bodies)
            if shifted.get("filter_removed"):
                names["_xlnm._FilterDatabase"] = None
            elif tinfo.get("filter_grew"):
                names["_xlnm._FilterDatabase"] = tinfo["filter_grew"]
            breaks, unmoved = list(tinfo.get("breaks") or []), set()
            has_formula = bool(tinfo.get("has_formula")) or (
                "has_formula" not in tinfo and _has_formula_bytes(replaced[sheet_path]))
            names_in_zip = set(zin.namelist())
            for other_name, part in _worksheet_parts(zin):
                if part == sheet_path or part not in names_in_zip:
                    continue
                if has_formula and not (deleted and self_sheet):
                    break                    # 더 볼 것이 없다
                odata = zin.read(part)
                has_formula = has_formula or _has_formula_bytes(odata)
                if deleted and self_sheet:
                    new = _rewrite_other_sheet(odata, deleted, self_sheet, breaks, other_name,
                                               sheets=sheets)
                    rules = row_shift.rewrite_other_rules(
                        odata if new is None else new, deleted, self_sheet, sheets)
                    new = new if rules is None else rules
                    if new is not None:
                        replaced[part] = new
                    if b"sparkline" in odata:
                        unmoved |= row_shift.unmoved_sparklines(odata, part, deleted, self_sheet, sheets, False)
            if deleted and self_sheet:       # 행을 지우지 않는 저장은 이 부품들을 읽지 않는다
                unmoved |= row_shift.unmoved_ranges(zin, replaced, dropped, deleted, self_sheet, sheets)
                if b"sparkline" in replaced[sheet_path]:
                    unmoved |= row_shift.unmoved_sparklines(replaced[sheet_path], sheet_path, deleted,
                                                            self_sheet, sheets, True)
            if table_refs is not None:
                _rewrite_table_refs(zin, replaced, dropped, table_refs, breaks, sheet_path, deleted)
            wb_part = "xl/workbook.xml"
            if wb_part in names_in_zip and ((deleted and self_sheet) or has_formula or names or table_refs):
                new = _rewrite_workbook_xml(zin.read(wb_part),
                                            deleted if self_sheet else set(),
                                            self_sheet, breaks, has_formula, sheets=sheets,
                                            names=names, table_refs=table_refs)
                if new is not None:
                    replaced[wb_part] = new
            manual = has_formula and wb_part in names_in_zip and _calc_mode_manual(zin.read(wb_part))
            lost = [f"{self_sheet}!{_cell_ref(r, c)}" if self_sheet else _cell_ref(r, c)
                    for r, c in tinfo.get("array_cells") or ()]
            if info is not None:
                info.setdefault("moved", {})[sheet_name] = (deleted, [n for n, _cols in added])
                info["recalc"] = bool(info.get("recalc")) or has_formula
                info["manual_calc"] = bool(info.get("manual_calc")) or manual
                info.setdefault("ref_breaks", []).extend(breaks)
                info.setdefault("unmoved", set()).update(unmoved)
                info.setdefault("array_cells", []).extend(lost)
            if (breaks or unmoved or lost) and not allow_ref_breaks:
                raise RefBreaksError(SaveRisks(breaks, unmoved, lost))

            for item in zin.infolist():
                # calcChain.xml 항상 제거 — 수식 패치/삽입/삭제 모두 계산 체인을 무효화함
                if item.filename in dropped:
                    continue
                if item.filename == "xl/styles.xml" and new_styles_bytes is not None:
                    data = new_styles_bytes
                elif item.filename in replaced:
                    data = replaced[item.filename]
                else:
                    data = zin.read(item.filename)
                # 뺀 부품을 가리키는 선언·관계를 걷어낸다 — 남기면 Excel 복구 창이 뜬다.
                data = _strip_dangling_refs(item.filename, data, dropped)
                zout.writestr(item, data)
        # 바꾸기 **전에** 확인한다 — 임시 파일을 비교와 같은 로더로 되읽어, 화면이
        # 약속한 결과 전체와 대조한다. 백업(.bak)은 만들지 않으므로(사용자 요청) 잘못 쓴
        # 파일로 원본을 덮으면 되돌릴 수단이 없다. 검증이 실패하면 임시 파일만 버리고
        # 원본은 손대지 않는다.
        unseen = {r: "" for r in slots.keep if isinstance(patches.get(r), ErrorText) and patches[r] not in _PLAIN_ERRORS}
        _verify_saved(tmp, _before_values(path_base, sheet_name), {**patches, **unseen},
                      insert_rows, delete_row_nums, delete_col_letters,
                      sheet_name, path_base, self_sheet, native_scope=native_scope,
                      append_at=added[0][0] if added else None)
        # 임시 파일을 원자적으로 교체(백업 .bak 은 만들지 않음 — 사용자 요청으로 제거).
        saved = replace_file(tmp, target, expect=expect)
        if info is not None:
            info["saved_stat"] = saved
    except Exception:
        if os.path.exists(tmp):
            os.remove(tmp)
        raise


# '수식 포함' 저장에서 수식이 들어갈 칸 — keep: 받는 칸의 수식을 그대로 두고 저장된 결과만 바꿀 좌표, hold: 보이는
# 결과가 없는 수식이 들어갈 좌표(빈 값이어도 칸을 지우지 않는다), hold_new: 새 행마다 그런 열 번호(0부터).
FormulaSlots = namedtuple("FormulaSlots", "keep hold hold_new", defaults=(frozenset(), frozenset(), ()))
_NO_FORMULAS = FormulaSlots()
_HELD = ("f", None)                      # 칸 종류 — 수식이 들어갈 자리
# 저장해도 되는 오류 결과. 새 오류(#CALC! 등)는 메타데이터(vm)가 없으면 Excel 이 파일을 열지 못한다
_PLAIN_ERRORS = frozenset(("#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA"))


def _under_formula(c_el, f_el, sst=lambda: None) -> None:
    """값이 든 칸 <c> 에 수식 <f> 를 얹는다 — 값은 저장된 결과(<v>)로 남는다.

    <f> 는 <v> 앞에 와야 한다. 글자 결과는 공유 · 인라인 문자열이 아니라 t="str" 의 <v> 다."""
    v_el, old, is_el = _cell_parts(c_el)
    kind = c_el.get("t")
    text = None
    if is_el is not None:
        text = _inline_text(is_el)
        c_el.remove(is_el)
    elif kind == "s" and v_el is not None:
        text = _SstIndex(v_el.text).text(sst())
    if text is not None:
        if v_el is not None:
            c_el.remove(v_el)
        c_el.set("t", "str")
        v_el = etree.SubElement(c_el, _TAG_V)
        v_el.text = text
        if _needs_space_preserve(text):
            v_el.set(_XML_SPACE, "preserve")
    elif kind == "e" and (v_el is None or v_el.text not in _PLAIN_ERRORS):
        c_el.attrib.pop("t")
        if v_el is not None:
            c_el.remove(v_el)
    if old is not None:
        c_el.remove(old)
    c_el.insert(0, f_el)


def _set_formula(c_el, text, is_text: bool, sst) -> None:
    """칸 <c> 에 수식을 적는다. text 가 None 이면 자리만 잡아 둔 칸을 빈 셀로 되돌리고, "" 이면 수식을 떼고 값만 남긴다."""
    if text is None:
        c_el.getparent().remove(c_el)
        return
    if text == "":
        v_el, f_el, _is = _cell_parts(c_el)
        if c_el.get("t") == "str":                 # 수식의 글자 결과 — 수식이 없으면 글자 칸으로 쓴다
            _set_cell_value(c_el, cell_scan.unescape(v_el.text or "") if v_el is not None else "", ("s", None))
        elif f_el is not None:
            c_el.remove(f_el)
            c_el.attrib.pop("cm", None)
        return
    for name in ("cm", "vm"):
        c_el.attrib.pop(name, None)
    f_el = c_el.makeelement(_TAG_F)
    f_el.text = text
    if _needs_space_preserve(text):
        f_el.set(_XML_SPACE, "preserve")
    _under_formula(c_el, f_el, sst)
    if is_text and c_el.find(_TAG_V) is None:      # 결과가 빈 글자인 수식 — 결과가 없는 수식과 구분된다
        c_el.set("t", "str")
        etree.SubElement(c_el, _TAG_V).text = ""


def _write_formulas(path: str, cells: dict, *, native_scope=None) -> bool:
    """값 저장이 끝난 작업 사본에 수식을 쓴다 → 통합문서가 수동 계산인가. 보이는 값은 하나도 바뀌지 않는다.

    cells = {시트: {저장된 파일의 좌표: (수식(_set_formula), 소스의 결과가 글자인가)}}."""
    tmp, sst = temp_beside(path, ".tmp_formula"), []

    def strings():
        if not sst:
            sst.append(_shared_strings_of(path))
        return sst[0]
    try:
        with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            dropped = {n for n in zin.namelist() if n in _DROP_PARTS}
            replaced, lost = {}, {}
            for sheet, todo in cells.items():
                lost[sheet] = {}
                part = _resolve_sheet_path(zin, sheet)
                replaced[part] = _put_formulas(zin.read(part), todo, strings, lost[sheet])
            workbook = zin.read(ooxml.WORKBOOK_XML)
            new = _rewrite_workbook_xml(workbook, set(), None, [], True)
            if new is not None:
                replaced[ooxml.WORKBOOK_XML] = new
            for item in zin.infolist():
                if item.filename not in dropped:
                    data = replaced.get(item.filename)
                    data = _strip_dangling_refs(item.filename, zin.read(item.filename) if data is None else data, dropped)
                    zout.writestr(item, data)
        for sheet in cells:
            _verify_saved(tmp, _before_values(path, sheet), lost[sheet], sheet_name=sheet, native_scope=native_scope)
        replace_file(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)
    return _calc_mode_manual(workbook)


def _put_formulas(data: bytes, todo: dict, sst, lost: dict) -> bytes:
    """lost 에는 결과를 저장할 수 없는 새 오류(_under_formula)라 빈칸으로 읽힐 좌표를 {좌표: ""} 로 담는다."""
    tree = etree.fromstring(data)
    sheetdata = tree.find(_TAG_SHEETDATA)
    existing, row_map = _index_sheet(sheetdata, todo)
    shared = _shared_groups(sheetdata)           # 공유 수식의 주인을 덮을 수 있다
    new_rows, touched = [], []
    for ref, (text, is_text) in todo.items():
        c_el = existing.get(ref)
        if c_el is None:
            if not text:
                continue
            n = int(_COL_RE.match(ref).group(2))
            row_el = row_map.get(n)
            if row_el is None:
                row_el = row_map[n] = etree.SubElement(sheetdata, _TAG_ROW)
                row_el.set("r", str(n))
                new_rows.append(row_el)
            c_el = etree.SubElement(row_el, _TAG_C)
            c_el.set("r", ref)
            touched.append(row_el)
        error = bool(text) and c_el.get("t") == "e"
        _set_formula(c_el, text, is_text, sst)
        if error and c_el.get("t") != "e":
            lost[ref] = ""
    for row_el in touched:
        row_el[:] = sorted(row_el, key=lambda e: column_index_from_string(_COL_RE.match(e.get("r", "A1")).group(1)))
    if new_rows:
        sheetdata[:] = sorted(sheetdata, key=lambda e: int(e.get("r", 0)))
    _repair_shared_formulas(sheetdata, shared)
    row_shift.set_dimension(tree, sheetdata, False)
    return etree.tostring(tree, xml_declaration=True, encoding="UTF-8", standalone=True)


_F_ELEM_RE = re.compile(rb"<(?:[A-Za-z_][\w.-]*:)?f[\s>/]")
# CT_Workbook 순서에서 calcPr 뒤에 오는 요소 — 새 calcPr 은 이것들 앞에 둔다.
_AFTER_CALCPR = frozenset({"oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr",
                           "smartTagTypes", "webPublishing", "fileRecoveryPr",
                           "webPublishObjects", "extLst"})


_CALC_MANUAL_RE = re.compile(
    rb"""<(?:[A-Za-z_][\w.-]*:)?calcPr\b[^>]*\bcalcMode\s*=\s*["']manual["']""")


def _calc_mode_manual(workbook_xml: bytes) -> bool:
    """workbook.xml 의 calcPr 가 수동 계산(calcMode="manual")인가. Excel 은 수동 계산 통합문서에서
    fullCalcOnLoad 를 따르지 않아, 저장 뒤 열어도 수식 결과가 옛 값이다(F9 를 눌러야 맞는다)."""
    return _CALC_MANUAL_RE.search(workbook_xml or b"") is not None


def _has_formula_bytes(data: bytes) -> bool:
    """시트 XML 에 수식(<f>)이 있나 — 파싱 없이 훑는다."""
    return _F_ELEM_RE.search(data or b"") is not None


def _worksheet_parts(zin):
    """[(시트 이름, 워크시트 부품 경로)] — workbook.xml 순서. 못 읽으면 []."""
    try:
        rp = "xl/_rels/workbook.xml.rels"
        rels = {r.get("Id"): _rel_target_part(rp, r)
                for r in _child_elements(etree.fromstring(zin.read(rp)))
                if (r.get("Type") or "").endswith("/worksheet")}
        out = []
        for sh in etree.fromstring(zin.read("xl/workbook.xml")).iter("{*}sheet"):      # 엄격한 Open XML 소스도 읽는다
            rid = next((v for k, v in sh.attrib.items() if k.endswith("}id")), None)
            if rels.get(rid):
                out.append((sh.get("name"), rels[rid]))
        return out
    except Exception:
        log.warning("워크시트 목록을 읽지 못했습니다", exc_info=True)
        return []


def _workbook_sheet_names(zin):
    """통합문서의 시트 이름들(casefold) — 3D 참조 판정용. 못 읽으면 None(낱말 모양으로 짐작한다)."""
    try:
        root = etree.fromstring(zin.read("xl/workbook.xml"))
    except Exception:
        return None
    names = frozenset((sh.get("name") or "").casefold() for sh in root.iter(f"{{{_NS}}}sheet")
                      if sh.get("name"))
    return names or None                      # Strict 등 다른 이름공간 — 짐작으로 돌아간다


def _rewrite_other_sheet(data: bytes, deleted, self_sheet, breaks, label, *, sheets=None):
    """다른 시트의 수식 중 self_sheet 를 이름으로 가리키는 참조를 행 삭제에 맞춘다.
    바뀐 것이 없으면 None(원래 바이트를 그대로 쓴다)."""
    if not deleted or not self_sheet or not _has_formula_bytes(data):
        return None
    if not any(ch in self_sheet for ch in "&<>'\"") and self_sheet.encode("utf-8") not in data:
        return None                          # 이 시트 이름이 아예 없다 — 파싱하지 않는다
    tree = etree.fromstring(data)
    sheetdata = tree.find(_TAG_SHEETDATA)
    if sheetdata is None:
        return None
    n = _rewrite_rows_in_formulas(sheetdata, deleted, self_sheet, {}, breaks=breaks,
                                  bare_self=False, sheet_label=label, sheets=sheets)
    if not n:
        return None
    return etree.tostring(tree, xml_declaration=True, encoding="UTF-8", standalone=True)


def _rewrite_table_refs(zin, replaced, dropped, table_refs, breaks, sheet_path, deleted) -> None:
    """없어진 표 · 이름이 바뀐 열을 쓰는 수식을 모든 시트와 표에서 고친다(replaced 를 채운다)."""
    gone = sorted(deleted or ())
    names = set(zin.namelist())
    label_of = {part: name for name, part in _worksheet_parts(zin)}
    for part in [*label_of, *sorted(n for n in names if n.startswith("xl/tables/"))]:
        if part not in names or part in dropped:
            continue

        def broke(el, old, new):
            if _ref_count(new) > _ref_count(old) and el.tag == _TAG_F:
                ref = el.getparent().get("r", "")
                at = _ref_parts(ref)
                if part == sheet_path and at:      # 이 시트는 당겨졌다 — 삭제 전 좌표로 알린다
                    ref = f"{at[0]}{_unshift_row(at[1], gone)}"
                breaks.append({"sheet": label_of.get(part), "cell": ref, "formula": "=" + old})
        new = table_refs.part(replaced[part] if part in replaced else zin.read(part), broke)
        if new is not None:
            replaced[part] = new


_NAME_END = re.compile(r"(\$?[A-Za-z]{1,3}\$?)(\d+)$")


def _grow_name(text: str, rows: int) -> str:
    """이름 정의 'Data!$A$7:$V$7' 의 끝을 rows 행 늘린다. 범위 모양이 아니면(#REF! 등) 그대로."""
    m = _NAME_END.search(text)
    if m is None:
        return text
    lead = text if ":" not in text[text.rfind("!") + 1:] else text[:m.start()].rstrip(":")
    return f"{lead}:{m.group(1)}{int(m.group(2)) + rows}"


def _rewrite_workbook_xml(data: bytes, deleted, self_sheet, breaks, recalc: bool, *, sheets=None,
                          names=None, table_refs=None):
    """workbook.xml — 이름 정의를 행 삭제에 맞추고, recalc 면 calcPr fullCalcOnLoad="1".
    바뀐 것이 없으면 None.

    names: 이 시트에만 해당하는 숨은 이름(자동 필터 · 외부 데이터 표)에 할 일 — {이름: 더 늘릴 행 수,
    또는 None 이면 이름을 뺀다}. table_refs: 이름 정의 속 표 참조를 고치는 row_shift.TableRefs."""
    root = etree.fromstring(data)
    if etree.QName(root).namespace != _NS:
        return None                          # Strict 등 — 손대지 않는다
    changed = False
    dn = root.find(f"{{{_NS}}}definedNames")
    if ((deleted and self_sheet) or names or table_refs) and dn is not None:
        order = [sh.get("name") for sh in root.iter(f"{{{_NS}}}sheet")]
        here = str(order.index(self_sheet)) if self_sheet in order else None
        for el in list(dn):
            if el.tag != f"{{{_NS}}}definedName" or not el.text:
                continue
            old = el.text
            todo = (names or {}).get(el.get("name"), 0) if el.get("localSheetId") == here else 0
            if todo is None:                 # 풀린 필터 · 없어진 표의 이름
                dn.remove(el)
                changed = True
                continue
            new = old
            if deleted and self_sheet:
                new = _rewrite_formula_rows(old, deleted, self_sheet, bare_self=False, sheets=sheets)
            if table_refs is not None:
                new = table_refs.fix(new)
            if todo:
                new = _grow_name(new, todo)
            if new != old:
                el.text = new
                changed = True
                if _ref_count(new) > _ref_count(old):
                    breaks.append({"sheet": None, "cell": "이름 " + (el.get("name") or ""),
                                   "formula": "=" + old})
        if not len(dn):                      # 빈 definedNames 는 Excel 이 거부한다
            root.remove(dn)
    if recalc:
        calc = root.find(f"{{{_NS}}}calcPr")
        if calc is None:
            calc = root.makeelement(f"{{{_NS}}}calcPr")
            idx = next((i for i, ch in enumerate(root)
                        if isinstance(ch.tag, str) and etree.QName(ch).localname in _AFTER_CALCPR),
                       len(root))
            root.insert(idx, calc)
        if calc.get("fullCalcOnLoad") not in ("1", "true"):
            calc.set("fullCalcOnLoad", "1")
            changed = True
    if not changed:
        return None
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _find_sheet_path_by_name(zin: zipfile.ZipFile, sheet_name: str):
    """워크북에서 sheet_name에 해당하는 워크시트 XML 경로를 해석. 못 찾으면 None.

    해석은 ooxml 모듈(단일 출처)에 위임한다 — 읽기(loaders)와 쓰기가 서로 다른 구현을
    갖고 있으면 '읽은 시트'와 '쓴 시트'가 갈라져 엉뚱한 시트에 저장될 수 있다.
    쓰기 경로는 worksheet 타입 rel 만 인정한다(엄격).
    """
    return ooxml.sheet_path_by_name(zin, sheet_name, require_worksheet_type=True)


def _resolve_sheet_path(zin: zipfile.ZipFile, sheet_name) -> str:
    """저장/서식병합 대상 시트 XML 경로 결정.
    이름이 지정됐는데 해당 워크북에 그 시트가 없으면 **activeTab로 폴백하지 않고 raise** —
    폴백하면 엉뚱한 시트에 패치가 쓰여 데이터가 손상되기 때문(예: A에만 있는 시트를 B에 저장).
    이름 미지정(단일 시트 등)일 때만 activeTab를 사용한다."""
    if sheet_name:
        p = _find_sheet_path_by_name(zin, sheet_name)
        if p is None:
            raise explained(ValueError(f"파일에 '{sheet_name}' 시트가 없어 저장할 수 없습니다. "
                                       f"해당 시트의 병합 준비를 취소한 후 다시 저장하세요."))
        return p
    return _find_active_sheet_path(zin)


def _find_active_sheet_path(zin: zipfile.ZipFile) -> str:
    """시트 이름 미지정(단일 시트 등)일 때 쓸 activeTab 시트 경로. 실패 시 관례적 첫 시트."""
    return ooxml.active_sheet_path(zin) or ooxml.DEFAULT_SHEET_PATH


# ── 서식(cell style) 크로스-파일 병합 ────────────────────────────────────────
# styleSheet 자식 스키마 순서 (신설 컨테이너 삽입 위치 결정용)
_STYLE_CHILD_ORDER = [
    "numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs",
    "cellStyles", "dxfs", "tableStyles", "colors", "extLst",
]


def _canon(el) -> bytes:
    """요소를 정규화(c14n)해 dedup 키로 사용 — 속성 순서/공백 차이에도 안정."""
    return etree.tostring(el, method="c14n")


def _child_container(root, name):
    """styleSheet 직계 자식 컨테이너를 로컬명으로 조회 (없으면 None)."""
    if root is None:
        return None
    return root.find(f"{{{_NS}}}{name}")


def _ensure_container(root, name):
    """컨테이너를 조회하고 없으면 스키마 순서를 지켜 생성해 반환."""
    el = _child_container(root, name)
    if el is not None:
        return el
    el = etree.Element(f"{{{_NS}}}{name}")
    order = _STYLE_CHILD_ORDER
    my_pos = order.index(name) if name in order else len(order)
    # 나보다 스키마상 뒤에 오는 첫 형제 앞에 삽입
    insert_before = None
    for child in root:
        tag = etree.QName(child).localname
        pos = order.index(tag) if tag in order else len(order)
        if pos > my_pos:
            insert_before = child
            break
    if insert_before is not None:
        insert_before.addprevious(el)
    else:
        root.append(el)
    return el


def _read_source_cells_py(src_zip, sheet_name, refs) -> tuple:
    """소스 시트에서 **요청한 좌표만** 읽는다 — (서식 번호, 값 종류, 숫자 칸의 서식 번호).

    서식 번호    {좌표: s}           int(s) 가 안 되면 뺀다(같은 좌표가 여러 번이면 마지막 유효값).
    값 종류      {좌표: (종류, 저장값)}  _source_cell_kind 가 정한 칸만.
    숫자 칸 서식 {좌표: s, 없으면 0}   날짜 체계(1900/1904) 보정용.
    """
    wanted = refs if isinstance(refs, (set, frozenset)) else set(refs)
    sheet_path = _resolve_sheet_path(src_zip, sheet_name)
    if sheet_path not in src_zip.namelist():
        return {}, {}, {}
    sd = etree.fromstring(src_zip.read(sheet_path)).find(_TAG_SHEETDATA)
    styles: dict = {}
    kinds: dict = {}
    num_styles: dict = {}
    if sd is None or not wanted:
        return styles, kinds, num_styles
    for row_el in sd:
        for c_el in row_el:
            ref = c_el.get("r")
            if not ref or ref not in wanted:
                continue
            s = c_el.get("s")
            style = _style_no(s)
            if style is not None:
                styles[ref] = style
            kind = _source_cell_kind(c_el)
            if kind is None:
                kinds.pop(ref, None)
            else:
                kinds[ref] = kind
                if kind[0] == "n":
                    style = _style_no(s or "0")
                    if style is not None:
                        num_styles[ref] = style
    return styles, kinds, num_styles


def _style_no(s):
    """서식 번호 글자(s 속성) → 숫자. 없거나 숫자가 아니면 None."""
    try:
        return None if s is None else int(s)
    except ValueError:
        return None


class _SourceCells:
    """저장 하나 동안 소스 칸의 서식 번호와 값 종류를 **한 번에** 읽어 둔다.

    두 준비 단계(_prepare_source_kinds · _prepare_style_merge)가 같은 좌표를 쓴다. 따로 읽자
    큰 시트의 XML 을 두 번 풀고 두 번 파싱해 저장이 최대 1초 늘었다(v237). 네이티브가 확신하지
    못하는 시트는 _read_source_cells_py 가 읽고, 결과는 같다.
    """

    def __init__(self, native_scope=None):
        self._scope = _native_scope(native_scope, "cell_styles")
        self._seen: dict = {}            # (파일, 시트) → (읽은 좌표, 결과)

    def read(self, src_zip, sheet_name, refs) -> tuple:
        """(서식 번호, 값 종류, 숫자 칸의 서식 번호) — _read_source_cells_py 와 같다.
        먼저 읽은 좌표가 refs 를 담고 있으면 다시 읽지 않는다(더 많은 칸이 들어 있을 수 있다)."""
        refs = frozenset(refs)
        key = (src_zip.filename, sheet_name)
        got = self._seen.get(key)
        if got is None or not refs <= got[0]:
            got = self._seen[key] = (refs, self._read(src_zip, sheet_name, refs))
        return got[1]

    def _read(self, src_zip, sheet_name, refs):
        if not self._scope.native_enabled():
            self._scope.bypass("cell_styles", "off")
            return _read_source_cells_py(src_zip, sheet_name, refs)
        sheet_path = _resolve_sheet_path(src_zip, sheet_name)
        if sheet_path not in src_zip.namelist():
            return {}, {}, {}
        data = src_zip.read(sheet_path)
        asked = list(refs)

        def scan(module):
            if any(type(r) is not str or not r.isascii() for r in asked):
                raise native.NativeRefused("N4.request")
            return module.cell_facts(data, asked)

        result = self._scope.dispatch("cell_styles", scan, requires="cell_facts",
                                      refusal=lambda value: value[0])
        if result is native.FALLBACK:
            return _read_source_cells_py(src_zip, sheet_name, refs)
        styles: dict = {}
        kinds: dict = {}
        num_styles: dict = {}
        nos: dict = {}                   # 서식 번호 글자는 몇 가지뿐이다 — 한 번씩만 바꾼다
        for i, s, kind, raw in result[1]:
            ref = asked[i]
            pair = nos.get(s)
            if pair is None:
                pair = nos[s] = (_style_no(s), _style_no(s or "0"))
            if pair[0] is not None:
                styles[ref] = pair[0]
            if kind is not None:
                kinds[ref] = (kind, raw)
                if kind == "n" and pair[1] is not None:
                    num_styles[ref] = pair[1]
        return styles, kinds, num_styles


def _source_styles(cells) -> dict:
    """소스 칸의 서식 번호 {좌표: s} — 값이 있는데 s 속성이 없는 칸은 기본 서식 0 이다.

    빼고 넘기면 대상 칸의 날짜 서식이 남아 숫자 5 가 1900-01-05 로 읽히고, 저장 검증이 저장 전체를 막았다.
    소스에 칸 자체가 없으면 넣지 않는다(대상의 서식을 그대로 둔다)."""
    styles, kinds, _num_styles = cells
    return {**dict.fromkeys(kinds, 0), **styles}


class _StyleMerger:
    """소스 styles.xml의 셀 스타일을 대상 styles.xml에 병합하고
    소스 s 인덱스 → 대상 s 인덱스 매핑을 제공한다.
    동일 요소는 c14n 동등성으로 dedup, 소스 인덱스별 캐시로 재작업 방지.
    theme/indexed 색상은 원문 그대로 복사(재매핑하지 않음 — 알려진 한계)."""

    def __init__(self, src_root, dst_root):
        self.modified = False
        self.src_fonts = _child_container(src_root, "fonts")
        self.src_fills = _child_container(src_root, "fills")
        self.src_borders = _child_container(src_root, "borders")
        self.src_cellxfs = _child_container(src_root, "cellXfs")
        self.src_csxfs = _child_container(src_root, "cellStyleXfs")

        self.dst_root = dst_root
        self.dst_fonts = _ensure_container(dst_root, "fonts")
        self.dst_fills = _ensure_container(dst_root, "fills")
        self.dst_borders = _ensure_container(dst_root, "borders")
        self.dst_cellxfs = _ensure_container(dst_root, "cellXfs")
        self.dst_csxfs = _ensure_container(dst_root, "cellStyleXfs")

        # dst dedup 인덱스 (canon → index)
        self._idx_fonts = self._build_idx(self.dst_fonts)
        self._idx_fills = self._build_idx(self.dst_fills)
        self._idx_borders = self._build_idx(self.dst_borders)
        self._idx_cellxfs = self._build_idx(self.dst_cellxfs)
        self._idx_csxfs = self._build_idx(self.dst_csxfs)

        # numFmt: 소스 id→code, 대상 code→id + 사용중 id 집합
        self.src_numfmt_code = self._read_numfmts(src_root)
        self.dst_numfmt_by_code, self.dst_numfmt_ids = self._read_dst_numfmts(dst_root)

        # 소스 인덱스별 캐시
        self._cache_xf: dict = {}
        self._cache_font: dict = {}
        self._cache_fill: dict = {}
        self._cache_border: dict = {}
        self._cache_csxf: dict = {}
        self._cache_numfmt: dict = {}

    @staticmethod
    def _build_idx(container) -> dict:
        idx: dict[bytes, int] = {}
        if container is not None:
            for i, el in enumerate(container):
                idx.setdefault(_canon(el), i)
        return idx

    @staticmethod
    def _read_numfmts(root) -> dict:
        out: dict[int, str] = {}
        nf = _child_container(root, "numFmts")
        if nf is not None:
            for el in nf:
                try:
                    out[int(el.get("numFmtId"))] = el.get("formatCode", "")
                except (TypeError, ValueError):
                    pass
        return out

    @staticmethod
    def _read_dst_numfmts(root):
        by_code: dict[str, int] = {}
        ids: set[int] = set()
        nf = _child_container(root, "numFmts")
        if nf is not None:
            for el in nf:
                try:
                    fid = int(el.get("numFmtId"))
                except (TypeError, ValueError):
                    continue
                ids.add(fid)
                by_code.setdefault(el.get("formatCode", ""), fid)
        return by_code, ids

    def _set_count(self, container):
        container.set("count", str(len(container)))

    def _dedup_append(self, el, dst_container, idx_map, cache, cache_key):
        """el 을 dst_container 에 c14n-dedup 삽입하고, 그 인덱스를 cache[cache_key]에
        기록·반환한다. 세 remap 메서드(_map_container/_map_style_xf/map_index)의 공통 꼬리."""
        key = _canon(el)
        i = idx_map.get(key)
        if i is None:
            i = len(dst_container)
            dst_container.append(el)
            idx_map[key] = i
            self._set_count(dst_container)
            self.modified = True
        cache[cache_key] = i
        return i

    def _map_container(self, src_container, dst_container, idx_map, cache, src_idx):
        """fonts/fills/borders 공통 remap — dst 인덱스 반환."""
        if src_idx in cache:
            return cache[src_idx]
        if src_container is None or src_idx < 0 or src_idx >= len(src_container):
            cache[src_idx] = 0
            return 0
        el = deepcopy(src_container[src_idx])
        return self._dedup_append(el, dst_container, idx_map, cache, src_idx)

    def _map_numfmt(self, src_id: int) -> int:
        if src_id in self._cache_numfmt:
            return self._cache_numfmt[src_id]
        code = self.src_numfmt_code.get(src_id)
        if code is None:
            self._cache_numfmt[src_id] = 0
            return 0
        nid = self.dst_numfmt_by_code.get(code)
        if nid is None:
            nid = max(163, *self.dst_numfmt_ids) + 1 if self.dst_numfmt_ids else 164
            nf = _ensure_container(self.dst_root, "numFmts")
            el = etree.SubElement(nf, f"{{{_NS}}}numFmt")
            el.set("numFmtId", str(nid))
            el.set("formatCode", code)
            self._set_count(nf)
            self.dst_numfmt_by_code[code] = nid
            self.dst_numfmt_ids.add(nid)
            self.modified = True
        self._cache_numfmt[src_id] = nid
        return nid

    def _remap_xf_ids(self, xf):
        """xf 요소(deepcopy본)의 numFmtId/fontId/fillId/borderId를 대상 인덱스로 remap."""
        nid = xf.get("numFmtId")
        if nid is not None:
            try:
                if int(nid) >= 164:
                    xf.set("numFmtId", str(self._map_numfmt(int(nid))))
            except ValueError:
                pass
        for attr, src_c, dst_c, idx_map, cache in (
            ("fontId", self.src_fonts, self.dst_fonts, self._idx_fonts, self._cache_font),
            ("fillId", self.src_fills, self.dst_fills, self._idx_fills, self._cache_fill),
            ("borderId", self.src_borders, self.dst_borders, self._idx_borders, self._cache_border),
        ):
            v = xf.get(attr)
            if v is not None:
                try:
                    xf.set(attr, str(self._map_container(src_c, dst_c, idx_map, cache, int(v))))
                except ValueError:
                    pass

    def _map_style_xf(self, src_idx: int) -> int:
        """cellStyleXfs 항목 remap — dst cellStyleXfs 인덱스 반환."""
        if src_idx in self._cache_csxf:
            return self._cache_csxf[src_idx]
        if self.src_csxfs is None or src_idx < 0 or src_idx >= len(self.src_csxfs):
            self._cache_csxf[src_idx] = 0
            return 0
        xf = deepcopy(self.src_csxfs[src_idx])
        self._remap_xf_ids(xf)
        return self._dedup_append(
            xf, self.dst_csxfs, self._idx_csxfs, self._cache_csxf, src_idx)

    def map_index(self, src_s):
        """소스 <c s> 인덱스 → 대상 cellXfs 인덱스. 해결 불가 시 None."""
        if src_s is None:
            return None
        if src_s in self._cache_xf:
            return self._cache_xf[src_s]
        if self.src_cellxfs is None or src_s < 0 or src_s >= len(self.src_cellxfs):
            return None
        xf = deepcopy(self.src_cellxfs[src_s])
        self._remap_xf_ids(xf)
        xfid = xf.get("xfId")
        if xfid is not None:
            try:
                xf.set("xfId", str(self._map_style_xf(int(xfid))))
            except ValueError:
                xf.set("xfId", "0")
        return self._dedup_append(
            xf, self.dst_cellxfs, self._idx_cellxfs, self._cache_xf, src_s)


def _prepare_style_merge(zin, sheet_path, src_path, src_sheet_name,
                         patch_style_src, insert_rows, source_cells):
    """저장 전 스타일 pre-pass. 반환: (patch_styles|None, new_styles_bytes|None, insert_rows).
    insert_rows는 (col, val, src_ref) 3원소를 (col, val, dst_s|None)로 변환한 결과.
    실패/미적용 시 patch_styles/new_styles_bytes=None, insert는 (col, val) 2원소로 스트립.
    source_cells 는 저장 하나의 소스 칸 읽기다 — 값 종류를 읽을 때 함께 읽은 서식 번호를 쓴다."""
    def _strip(rows):
        if not rows:
            return rows
        return [[(c[0], c[1]) for c in cells] for cells in rows]

    if isinstance(src_path, dict):
        return _prepare_style_merge_multi(zin, src_path, patch_style_src, insert_rows, _strip,
                                          source_cells)
    try:
        has_insert_src = bool(insert_rows) and any(
            len(c) > 2 and c[2] is not None for cells in insert_rows for c in cells)
        if not src_path or not (patch_style_src or has_insert_src):
            return None, None, _strip(insert_rows)
        if "xl/styles.xml" not in zin.namelist():
            return None, None, _strip(insert_rows)

        dst_styles_root = etree.fromstring(zin.read("xl/styles.xml"))
        with zipfile.ZipFile(src_path, "r") as src_zin:
            if "xl/styles.xml" not in src_zin.namelist():
                return None, None, _strip(insert_rows)
            src_styles_root = etree.fromstring(src_zin.read("xl/styles.xml"))
            wanted = set((patch_style_src or {}).values())
            wanted |= {c[2] for cells in (insert_rows or []) for c in cells
                       if len(c) > 2 and c[2] is not None}
            src_cell_s = _source_styles(source_cells.read(src_zin, src_sheet_name, wanted))

        merger = _StyleMerger(src_styles_root, dst_styles_root)

        patch_styles: dict[str, int] = {}
        for tref, sref in (patch_style_src or {}).items():
            s = src_cell_s.get(sref)
            if s is not None:
                di = merger.map_index(s)
                if di is not None:
                    patch_styles[tref] = di

        new_inserts = []
        for cells in (insert_rows or []):
            row2 = []
            for cell in cells:
                col_idx, val = cell[0], cell[1]
                sref = cell[2] if len(cell) > 2 else None
                dst_s = None
                if sref is not None:
                    s = src_cell_s.get(sref)
                    if s is not None:
                        dst_s = merger.map_index(s)
                row2.append((col_idx, val, dst_s))
            new_inserts.append(row2)

        new_styles_bytes = None
        if merger.modified:
            new_styles_bytes = etree.tostring(
                dst_styles_root, xml_declaration=True, encoding="UTF-8", standalone=True)

        return (patch_styles or None), new_styles_bytes, (
            new_inserts if insert_rows else insert_rows)
    except native.NativeRequiredError:
        raise
    except Exception:
        # 서식 병합 실패 → 값만 병합(서식 없이). 사용자에겐 조용하지만 진단 로그로 남긴다.
        log.warning("서식 병합 pre-pass 실패(값만 병합): src=%s", src_path, exc_info=True)
        return None, None, _strip(insert_rows)


def _prepare_style_merge_multi(zin, sources: dict, patch_style_src, insert_rows, _strip,
                               source_cells):
    """여러 소스 파일의 서식을 한 대상에 합친다 — 서식 좌표는 (태그, 좌표).

    소스마다 _StyleMerger 를 **차례로** 만든다. 병합기는 만들 때 대상 styles.xml 을 색인하므로,
    먼저 끝난 소스가 대상에 더한 서식을 다음 소스가 보고 같은 것은 다시 더하지 않는다.
    한 소스가 실패하면 그 소스의 칸만 서식 없이 쓴다(값은 그대로 — 단일 소스 경로와 같은 원칙).
    """
    def tag_of(ref):
        return ref[0] if isinstance(ref, tuple) else None

    try:
        if "xl/styles.xml" not in zin.namelist():
            return None, None, _strip(insert_rows)
        dst_root = etree.fromstring(zin.read("xl/styles.xml"))
    except Exception:
        log.warning("서식 병합 pre-pass 실패(값만 병합): 대상 styles.xml", exc_info=True)
        return None, None, _strip(insert_rows)

    mapped: dict = {}            # (태그, 좌표) → 대상 s
    modified = False
    for tag, (path, sheet) in sources.items():
        refs = {r for r in (patch_style_src or {}).values() if tag_of(r) == tag}
        refs |= {c[2] for cells in (insert_rows or []) for c in cells
                 if len(c) > 2 and tag_of(c[2]) == tag}
        if not refs or not path:
            continue
        try:
            with zipfile.ZipFile(path, "r") as src_zin:
                if "xl/styles.xml" not in src_zin.namelist():
                    continue
                src_root = etree.fromstring(src_zin.read("xl/styles.xml"))
                src_cell_s = _source_styles(source_cells.read(src_zin, sheet, {r[1] for r in refs}))
            merger = _StyleMerger(src_root, dst_root)
            for ref in refs:
                s = src_cell_s.get(ref[1])
                if s is not None:
                    di = merger.map_index(s)
                    if di is not None:
                        mapped[ref] = di
            modified = modified or merger.modified
        except native.NativeRequiredError:
            raise
        except Exception:
            log.warning("서식 병합 실패(이 소스는 값만): src=%s", path, exc_info=True)

    patch_styles = {t: mapped[s] for t, s in (patch_style_src or {}).items() if s in mapped}
    new_inserts = [[(c[0], c[1], mapped.get(c[2]) if len(c) > 2 else None) for c in cells]
                   for cells in (insert_rows or [])]
    new_styles_bytes = (etree.tostring(dst_root, xml_declaration=True, encoding="UTF-8",
                                       standalone=True) if modified else None)
    return (patch_styles or None), new_styles_bytes, (new_inserts if insert_rows else insert_rows)


def _is_numeric(val: str) -> bool:
    """숫자 셀로 써도 **보이는 글자가 한 자도 바뀌지 않는** 값만 True.

    예전에는 float() 로 파싱만 되면 숫자로 썼다. 그래서 '01'·'007'·'210000\\t'·'nan'·
    '1_0' 같은 값이 숫자 셀이 돼, 저장하면 값이 조용히 바뀌었다 —
    실측: 실제 빌드 파일 사본에 '01' 을 그대로 저장하면 파일에는 '1' 이 남았다.

    그래서 '숫자로 썼다가 우리 로더로 되읽으면 원문 그대로인가'를 기준으로 삼는다.
    되읽기 표기는 loaders._cell_to_str 과 같은 규칙(정수형 float 은 정수로)이며,
    두 규칙이 어긋나지 않도록 테스트로 묶어 두었다.

    (실측 영향 범위: 실제 빌드 데이터 60개 파일의 숫자형 셀 193,772개 중 이 규칙으로
     문자 셀이 되는 것은 27개뿐이다 — 앞자리 0 23개, 끝에 탭이 붙은 4개. 둘 다 예전엔
     저장하면서 값이 뭉개지던 셀이다.)
    """
    if not isinstance(val, str):
        return False
    try:
        f = float(val)
    except (ValueError, TypeError, OverflowError):
        return False
    try:
        back = str(int(f)) if f == int(f) else str(f)
    except (ValueError, OverflowError):     # nan / inf — 숫자로 쓰면 값이 사라진다
        return False
    return back == val


def _source_cell_kind(c_el):
    """소스 칸 <c> 의 값 종류 — (종류, 저장값). 정할 수 없으면 None.

    종류는 쓸 때 쓰는 이름이다 — 's' 문자열, 'n' 숫자(날짜도 숫자 + 날짜 서식), 'b' 논리값,
    'e' 오류값, 'd' ISO 날짜 글자. 문자열은 저장값이 필요 없다(보이는 글자가 곧 값이다).
    수식 칸은 **캐시 값**의 종류다 — 병합은 계산값을 값으로 옮긴다(값 붙여넣기).
    """
    t = c_el.get("t") or "n"
    v_el, f_el, _is_el = _cell_parts(c_el)
    raw = v_el.text if v_el is not None else None
    if f_el is not None:
        if t == "str":
            return ("s", None)
        if t in ("n", "b", "e") and raw:
            return (t, raw)
        return None
    if t in ("s", "inlineStr", "str"):
        return ("s", None)
    if t in ("n", "b", "e", "d") and raw:
        return (t, raw)
    return None


def _workbook_is_1904(zin) -> bool:
    """통합문서가 1904 날짜 체계(workbookPr date1904)인가. 못 읽으면 False(1900 체계, Excel 기본)."""
    try:
        root = etree.fromstring(zin.read("xl/workbook.xml"))
    except Exception:
        return False
    pr = root.find(f"{{{_NS}}}workbookPr")
    return pr is not None and (pr.get("date1904") or "").strip().lower() in ("1", "true")


# 1904 체계의 일련번호 0(1904-01-01)은 1900 체계의 1462 다.
_DATE1904_DELTA = 1462


# 같은 글자끼리만 한 조각이다 — 내장 47 'mmss.0' 의 mm 은 ss 앞의 분이다('mmss' 를 한 조각으로 보면 월로 오인).
_FMT_PART = re.compile(r'"[^"]*"|\\.|_.|\*.|\[[^\]]*\]|am/pm|a/p|y+|m+|d+|h+|s+', re.I)


def _format_has_date_part(code: str) -> bool:
    """숫자 서식에 **날짜 부분**(연 y · 월 m · 일 d)이 있는가. 시각(h · 분 m · s · AM/PM)과 기간([h] · [mm] ·
    [ss])만 있는 서식은 날짜 체계(1900/1904)와 관계없는 숫자다. 분 m 은 Excel 규칙대로 h 바로 뒤이거나 s 바로
    앞의 m 이다. 따옴표 글자 · 역슬래시 · _ · * 다음 글자 · [색 · 조건 · 지역] 은 서식 기호가 아니다."""
    toks = []
    for part in _FMT_PART.findall(code or ""):
        t = part.lower()
        if t[0] in "ymdhs":
            toks.append(t[0])
        elif t.startswith("[") and len(t) > 2:
            inner = set(t[1:-1])
            if inner == {"h"}:
                toks.append("h")
            elif inner == {"m"}:
                toks.append("M")           # 경과 분 — 월이 아니다
            elif inner == {"s"}:
                toks.append("s")
    for i, t in enumerate(toks):
        if t in "yd":
            return True
        if t == "m":
            prev = toks[i - 1] if i else ""
            nxt = toks[i + 1] if i + 1 < len(toks) else ""
            if prev != "h" and nxt != "s":
                return True
    return False


def _date_style_ids(src_zip) -> dict:
    """cellXfs 번호 → 날짜 체계가 다른 통합문서로 옮길 때 일련번호를 고칠 **날짜 · 시각 서식**인가.

    값은 서식에 날짜 부분(y · 월 m · d)이 있는가(_format_has_date_part)다. 기간 서식([h]:mm · [mm]:ss)은
    빠진다 — 로더가 날짜 체계와 관계없는 기간(timedelta)으로 읽고 Excel 도 그렇게 보인다. 옮기면 1904 → 1900
    에서 1462일이 더해지거나 1900 → 1904 에서 옮길 수 없는 날짜로 보고 글자로 썼다(검수 보완 3회차 F3).

    시각 서식(hh:mm · h:mm AM/PM · mm:ss)도 여기 든다. 일련번호가 1 이상이면 로더 · Excel 모두 날짜가 있는
    날짜시각(2026-12-21 13:45 를 '13:45' 로 보이는 칸)이라 옮겨야 한다 — 옮기지 않자 대상 체계에서 4년 어긋난
    날짜로 읽혀 저장 검증이 저장 전체를 막았다(검수 보완 4회차). 정수 일 이동이라 Excel 에 보이는 시각은 같다."""
    from openpyxl.styles.numbers import BUILTIN_FORMATS, is_date_format, is_timedelta_format
    try:
        root = etree.fromstring(src_zip.read("xl/styles.xml"))
    except Exception:
        return {}
    custom = {}
    nf = root.find(f"{{{_NS}}}numFmts")
    if nf is not None:
        for el in nf:
            try:
                custom[int(el.get("numFmtId"))] = el.get("formatCode", "")
            except (TypeError, ValueError):
                pass
    out = {}
    xfs = root.find(f"{{{_NS}}}cellXfs")
    if xfs is None:
        return out
    for i, xf in enumerate(xfs):
        try:
            fid = int(xf.get("numFmtId") or 0)
        except ValueError:
            continue
        code = custom.get(fid, BUILTIN_FORMATS.get(fid, ""))
        if not code or not is_date_format(code):
            continue
        part = _format_has_date_part(code)
        # 기간 서식이라도 날짜 부분이 있으면(dd [hh]:mm) 로더(calamine)는 날짜시각으로 읽는다 — 로더를 따른다
        if part or not is_timedelta_format(code):
            out[i] = part
    return out


def _date_serial_moves(raw, has_date_part: bool) -> bool:
    """이 날짜 · 시각 서식 칸의 일련번호를 날짜 체계에 맞춰 옮기는가.

    날짜 부분이 있는 서식은 늘 옮긴다 — 1904 체계의 일련번호 0 · 0.25 는 1904-01-01 · 1904-01-01 06:00 이라는
    실제 날짜다. 옮기지 않자 1900 대상에 0 · 0.25 가 그대로 들어가 Excel 에서 '1900-01-00' 이 됐고, 로더는 양쪽을
    시각 '00:00:00' 으로 보여 검증도 못 잡았다(검수 보완 4회차). 옮긴 1462.25 는 로더가 날짜시각으로 읽어 화면 값
    (시각)과 달라지므로 저장 검증이 원본을 지킨다(9afcd35 와 같다). 시각만 있는 서식은 일련번호 1 이상(날짜가 있는
    날짜시각)일 때만 옮긴다 — 1 미만은 날짜 체계와 관계없는 시각이다."""
    if has_date_part:
        return True
    try:
        return float(raw) >= 1
    except (TypeError, ValueError):
        return False


def _shift_date_serial(raw: str, delta: int) -> str | None:
    try:
        f = float(raw) + delta
    except (TypeError, ValueError):
        return None
    if f < 0:
        return None
    return str(int(f)) if f == int(f) else repr(f)


def _prepare_source_kinds(src_path, src_sheet_name, patch_style_src, insert_rows,
                          target_1904: bool = False, source_cells=None):
    """덮어쓸 칸·새 행 칸마다 **소스 칸의 값 종류** — 병합이 값의 종류를 바꾸지 않게 한다.

    병합 값은 화면에 보이는 글자로 넘어온다. 그 글자만 보고 종류를 다시 짐작하면 날짜는
    글자 '3000-01-01' 이, 논리값은 글자 'true' 가, 글자 '10' 은 숫자 10 이, 글자 '=> …' 은
    **수식**이 됐다(Excel 이 파일을 못 연다). 그래서 소스 칸을 직접 읽어 원래 종류·저장값을
    그대로 옮긴다. 소스 좌표는 서식 좌표(patch_style_src · 새 행의 세 번째 원소)와 같다.

    반환: (patch_kinds {대상 좌표: 종류}, insert_kinds [새 행마다 {열: 종류}]).
    소스를 못 읽으면(CSV·JSON·시트 없음) 빈 결과 — 그 칸은 글자로 짐작하되 수식으로는 쓰지 않는다.
    .xls · .xlsb · CSV 처럼 XML 이 없는 소스의 종류는 value_types 가 따로 정한다.

    소스와 대상의 날짜 체계(1900 / 1904, target_1904)가 다르면 날짜 서식 칸의 일련번호를 1462 만큼 고친다.
    그대로 옮기면 날짜가 4년 어긋나 저장 검증이 같은 저장의 다른 칸까지 통째로 막았다(검수 보완 2회차 F3).
    """
    patch_kinds: dict = {}
    insert_kinds = [{} for _ in (insert_rows or ())]
    if not src_path:
        return patch_kinds, insert_kinds
    multi = isinstance(src_path, dict)

    def split(sref):
        if multi:
            return sref if (isinstance(sref, tuple) and len(sref) == 2) else (None, None)
        return None, sref

    want: dict = defaultdict(set)
    for sref in (patch_style_src or {}).values():
        tag, ref = split(sref)
        if ref:
            want[tag].add(ref)
    for cells in (insert_rows or ()):
        for cell in cells:
            if len(cell) > 2 and cell[2] is not None:
                tag, ref = split(cell[2])
                if ref:
                    want[tag].add(ref)
    if not want:
        return patch_kinds, insert_kinds
    if source_cells is None:
        source_cells = _SourceCells()

    sources = (src_path.items() if multi else [(None, (src_path, src_sheet_name))])
    found: dict = {}
    for tag, (path, sheet) in sources:
        refs = want.get(tag)
        if not refs or not path:
            continue
        try:
            with zipfile.ZipFile(path, "r") as src_zin:
                _, kinds, styles = source_cells.read(src_zin, sheet, refs)
                kinds = dict(kinds)
                src_1904 = _workbook_is_1904(src_zin)
                if src_1904 != bool(target_1904) and styles:
                    delta = _DATE1904_DELTA if src_1904 else -_DATE1904_DELTA
                    dates = _date_style_ids(src_zin)
                    for ref, sid in styles.items():
                        if sid in dates and _date_serial_moves(kinds[ref][1], dates[sid]):
                            fixed = _shift_date_serial(kinds[ref][1], delta)
                            # 옮길 수 없는 날짜(1904 체계에 없는 1900~1903년)는 종류를 모른 채로 —
                            # 글자로 쓴다(값은 잃지 않는다).
                            if fixed is None:
                                kinds.pop(ref, None)
                            else:
                                kinds[ref] = ("n", fixed)
        except native.NativeRequiredError:
            raise
        except Exception:
            log.warning("소스 칸 종류를 읽지 못했습니다(글자로 짐작해 씁니다): %s",
                        path, exc_info=True)
            continue
        for ref, kind in kinds.items():
            found[(tag, ref)] = kind

    for tref, sref in (patch_style_src or {}).items():
        kind = found.get(split(sref))
        if kind is not None:
            patch_kinds[tref] = kind
    for i, cells in enumerate(insert_rows or ()):
        for cell in cells:
            if len(cell) > 2 and cell[2] is not None:
                kind = found.get(split(cell[2]))
                if kind is not None:
                    insert_kinds[i][cell[0]] = kind
    return patch_kinds, insert_kinds


def _writes_value(new_val: str, src=None) -> bool:
    """이 병합 값을 칸에 쓰는가 — 빈 값은 칸을 지운다. 단 빈 글자로 받은 값의 소스 칸이 **오류값**이면
    오류값을 옮겨 쓴다(보통은 비교가 오류 글자를 그대로 넘긴다). 수식이 들어갈 자리(_HELD)도 지우지 않는다."""
    return new_val != "" or bool(src and (src[0] == "e" and src[1] or src is _HELD))


def _needs_space_preserve(text: str) -> bool:
    """**앞뒤**에 공백·줄바꿈·탭이 있는 글자 — xml:space="preserve" 없이 쓰면 Excel 이 잘라 낸다.

    가운데의 줄바꿈·탭만 있는 글자에는 붙이지 않는다(Excel · openpyxl 과 같은 규칙). Excel 은
    그런 글자를 xml:space 없이도 그대로 읽는다(숨은 Excel 실측: '줄\n바꿈' · 'a\tb'). 네이티브 저장
    검사는 셀 글자 요소의 이 속성 · 이 값만 받는다(sheet_g.rs) — 다른 xml: 속성을 쓰면 검사가
    매번 Python 으로 넘어간다.
    """
    return text != text.strip()


_MAX_TEXT = 32767                        # Excel 한 칸의 글자 수 한도
_CONTROL = "[\x00-\x08\x0b-\x1f\ufffe\uffff]"
# 뒤 제어 문자의 '_x000D_' 가 '_' 로 시작하므로 '_x0041' + CR 도 '_x0041_' 로 읽힌다
_XSTRING_RE = re.compile(f"_(?=x[0-9A-Fa-f]{{4}}(?:_|{_CONTROL}))|{_CONTROL}")


def _xstring(text: str) -> str:
    """칸 글자를 Excel 이 적는 꼴로 — 제어 문자는 _x000B_, 글자 그대로의 '_x0041_' 은 _x005F_x0041_.

    세로 탭(Word 에서 붙여 넣은 줄바꿈)은 XML 에 그대로 적을 수 없어 저장 전체가 실패했고, 글자 '_x0041_' 은 읽을 때
    'A' 로 바뀌어 저장 검증에 막혔다."""
    return _XSTRING_RE.sub(lambda m: f"_x{ord(m.group(0)):04X}_", text)


def _check_text_lengths(patches, insert_rows) -> None:
    """Excel 한 칸의 한도보다 긴 글자(CSV · JSON 에서 온다)를 쓰면 Excel 이 파일을 열지 못한다 — 쓰지 않고 알린다."""
    texts = [v for v in (patches or {}).values()] + [c[1] for cells in insert_rows or () for c in cells]
    for text in texts:
        if text and len(text) > _MAX_TEXT // 2 and len(text.encode("utf-16-le", "surrogatepass")) // 2 > _MAX_TEXT:
            raise explained(ValueError(
                f"셀 하나에 저장할 수 있는 최대 글자 수({_MAX_TEXT:,}자)를 초과하는 값이 있어 저장할 수 없습니다. "
                f"원본 파일은 변경되지 않았습니다.\n값: {text[:30]}…\n"
                "해당 셀을 병합 준비에서 제외한 후 다시 저장하세요."))


def _set_cell_value(c_el, new_val: str, src=None, keep: bool = False):
    """셀 <c> 요소의 값을 설정 — 기존 자식을 지우고 **소스 칸과 같은 종류**로 다시 쓴다.

    src = 소스 칸의 (종류, 저장값)(_source_cell_kind). 있으면 그 종류 그대로 쓴다 —
    숫자·날짜·논리값·오류값은 원래 저장값(<v> 원문, 날짜는 일련번호)으로, 문자열은 문자열로.
    없으면(소스가 CSV·JSON 이거나 칸을 못 읽음) 글자만 보고 짐작한다: 되읽어 같은 글자가
    나오는 숫자만 숫자, 나머지는 문자열. 오류 칸에서 온 글자(ErrorText)는 오류값으로 쓴다 — 글자로 적힌
    '#N/A' 는 문자열이다.

    **'=' 로 시작해도 수식으로 쓰지 않는다.** 병합 값은 언제나 계산값(값 붙여넣기)이다 —
    글자 '=== 공지 ===' 를 <f> 로 쓰자 값이 사라지고 Excel 이 파일을 열지 못했다.

    문자열은 인라인 문자열(t="inlineStr")로 쓴다. 예전의 t="str" 은 수식 결과용 형식이라
    Excel 이 앞뒤 공백을 잘라 읽었다. 공백·줄바꿈이 있으면 xml:space="preserve" 를 붙인다.

    동적 배열 · 새 오류(#CALC! 등) · 셀 안의 그림에 붙는 메타데이터(cm · vm)도 뗀다. vm 을 남기면 Excel 이 새 값 대신
    옛 오류를 보여 주고, 저장할 때 새 값을 버린다.

    keep = 이 칸의 수식을 그대로 두고 저장된 결과만 바꾼다('수식 포함' 저장에서 두 파일의 수식이 같은 칸).
    """
    kept = c_el.find(_TAG_F) if keep else None
    if kept is not None:
        cm = c_el.get("cm")
        _set_cell_value(c_el, new_val, src)
        if src is _HELD:
            c_el.remove(c_el[0])
        _under_formula(c_el, kept)
        if cm is not None:                       # 동적 배열 수식의 표지 — 수식과 한 몸이다
            c_el.set("cm", cm)
        return
    for child in list(c_el):
        c_el.remove(child)
    for name in ("t", "cm", "vm"):
        c_el.attrib.pop(name, None)
    if not _writes_value(new_val, src):
        return
    if src is _HELD:
        etree.SubElement(c_el, _TAG_F)
        return
    kind, raw = src if src else (None, None)
    if kind in ("n", "b", "e", "d") and raw:
        if kind != "n":
            c_el.set("t", kind)
        etree.SubElement(c_el, _TAG_V).text = raw
        return
    if kind is None and isinstance(new_val, ErrorText):
        c_el.set("t", "e")
        etree.SubElement(c_el, _TAG_V).text = str(new_val)
        return
    if kind is None and _is_numeric(new_val):
        etree.SubElement(c_el, _TAG_V).text = new_val
        return
    c_el.set("t", "inlineStr")
    t_el = etree.SubElement(etree.SubElement(c_el, _TAG_IS), _TAG_T)
    t_el.text = _xstring(new_val)
    if _needs_space_preserve(new_val):
        t_el.set(_XML_SPACE, "preserve")


# 수식 안의 셀 참조를 알아보기 위한 조각들.
#   접두  : [1]Sheet!  /  'My Sheet'!  /  Sheet1!     (외부 통합문서·시트 지정)
#   A1    : B9  $B$9  B$9  $B9
#   행참조: 9:9  $9:$9                                 (행 전체)
# 시트 이름은 ASCII 가 아닐 수 있다 — [^\W\d] 는 '숫자가 아닌 낱말 글자'(유니코드
# 글자·밑줄)다. 이게 [A-Za-z_] 였을 때 [7]메뉴얼!$L$8:$M$15 를 외부 참조로 못 알아보고
# 그 범위를 조정해 버렸다(정답지 대조에서 잡힘).
_F_PREFIX = r"(?:\[[^\]]*\])?(?:'(?:[^']|'')*'|[^\W\d][\w.]*)[ ]*!"
_F_A1 = r"\$?[A-Za-z]{1,3}\$?\d+"
_F_ROW = r"\$?\d+"
_F_TOKEN = re.compile(
    rf"(?P<prefix>{_F_PREFIX})?"
    rf"(?P<ref>{_F_A1}:{_F_A1}|{_F_A1}|{_F_ROW}:{_F_ROW})(?![\w.(\[])")
# 끝의 부정 전방탐색: LOG10( · DEC2BIN( · 표2_[열] 처럼 좌표로 시작하는 함수·이름은 참조가 아니다. 없을 때는
# 3행을 지우면 LOG10(A5) 가 LOG9(A4) 가 돼 Excel 에서 #REF! 로 보였다.
_F_A1_PARTS = re.compile(r"^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$")
_F_ROW_PARTS = re.compile(r"^(\$?)(\d+)$")
REF_ERROR = "#REF!"


def _sheet_name_for_path(zin, sheet_path: str):
    """그 워크시트 XML 경로의 **시트 이름**. 못 찾으면 None.

    수식이 자기 시트를 이름으로 가리키는 경우가 있다(실측: 18개 파일 85,429건,
    `VLOOKUP(E2,TextUITable!$D:$E,2,0)` 같은 꼴). 그런 참조도 행 삭제 때 조정돼야
    하므로, 지금 고치는 시트가 어떤 이름인지 알아야 한다.
    """
    try:
        # Target 은 상대('worksheets/sheet1.xml')일 수도 절대('/xl/worksheets/...')일
        # 수도 있다 — 엑셀은 상대, openpyxl 은 절대로 쓴다. 둘 다 풀어 주는 기존
        # 헬퍼를 그대로 쓴다.
        rp = "xl/_rels/workbook.xml.rels"
        rels = {r.get("Id"): _rel_target_part(rp, r)
                for r in etree.fromstring(zin.read(rp))
                if isinstance(r.tag, str) and r.tag.endswith("Relationship")}
        for sh in etree.fromstring(zin.read("xl/workbook.xml")).iter(f"{{{_NS}}}sheet"):
            rid = next((v for k, v in sh.attrib.items() if k.endswith("}id")), None)
            if rels.get(rid) == sheet_path:
                return sh.get("name")
    except Exception:
        log.warning("시트 이름을 찾지 못했습니다: %s", sheet_path, exc_info=True)
    return None


def _shift_row_num(row: int, deleted_sorted: list, deleted_set: set):
    """삭제 뒤 그 행의 새 번호. 그 행이 지워졌으면 None."""
    if row in deleted_set:
        return None
    return row - bisect.bisect_left(deleted_sorted, row)


def _shift_span(r1: int, r2: int, deleted_sorted: list, deleted_set: set):
    """범위 [r1, r2] 의 삭제 뒤 범위. 하나도 안 남으면 None.

    **끝점에 규칙을 적용하는 게 아니다.** 양 끝이 모두 지워져도 가운데가 남으면 범위는
    살아 있다(실측: D={5,8} 일 때 B5:B8 → B5:B6 — 남은 6,7 이 새 5,6 이 된다).
    """
    lo, hi = (r1, r2) if r1 <= r2 else (r2, r1)
    while lo <= hi and lo in deleted_set:
        lo += 1
    while hi >= lo and hi in deleted_set:
        hi -= 1
    if lo > hi:
        return None
    return (_shift_row_num(lo, deleted_sorted, deleted_set),
            _shift_row_num(hi, deleted_sorted, deleted_set))


def _prefix_targets_self(prefix: str, self_sheet, bare_self: bool = True) -> bool:
    """그 접두가 **지금 고치는 시트**를 가리키나.

    외부 통합문서([1]X! 꼴)는 행을 지워도 바뀌지 않는다 — 다른 파일이니까. 같은 파일의
    다른 시트도 마찬가지다. 자기 시트를 이름으로 쓴 것만 조정 대상이다.
    bare_self=False 는 **다른 시트의 수식**을 고칠 때다 — 거기서 접두 없는 참조는 그 시트
    자신이라 건드리지 않는다.
    """
    if prefix is None:
        return bare_self                    # 이름 없음 = 그 수식이 있는 시트
    if "[" in prefix:
        return False                        # 외부 통합문서
    name = prefix.rstrip().rstrip("!").rstrip()
    if name.startswith("'") and name.endswith("'"):
        name = name[1:-1].replace("''", "'")
    return bool(self_sheet) and name == self_sheet


def _rewrite_one_ref(ref: str, deleted_sorted: list, deleted_set: set):
    """A1/범위/행참조 하나를 다시 쓴다. 통째로 사라지면 None."""
    if ":" in ref:
        a, b = ref.split(":", 1)
        ma, mb = _F_A1_PARTS.match(a), _F_A1_PARTS.match(b)
        if ma and mb:
            span = _shift_span(int(ma.group(4)), int(mb.group(4)),
                               deleted_sorted, deleted_set)
            if span is None:
                return None
            return (f"{ma.group(1)}{ma.group(2)}{ma.group(3)}{span[0]}:"
                    f"{mb.group(1)}{mb.group(2)}{mb.group(3)}{span[1]}")
        ra, rb = _F_ROW_PARTS.match(a), _F_ROW_PARTS.match(b)
        if ra and rb:
            span = _shift_span(int(ra.group(2)), int(rb.group(2)),
                               deleted_sorted, deleted_set)
            if span is None:
                return None
            return f"{ra.group(1)}{span[0]}:{rb.group(1)}{span[1]}"
        return ref
    m = _F_A1_PARTS.match(ref)
    if not m:
        return ref
    new = _shift_row_num(int(m.group(4)), deleted_sorted, deleted_set)
    if new is None:
        return None
    return f"{m.group(1)}{m.group(2)}{m.group(3)}{new}"


def _rewrite_formula_rows(formula: str, deleted, self_sheet=None, bare_self: bool = True,
                          sheets=None) -> str:
    """행을 지운 뒤의 수식 본문. 엑셀이 행 삭제 때 하는 일을 그대로 한다.

    규칙은 추측이 아니라 **엑셀에게 물어서** 정했다(탐침 시트 52개 사례).

      · 지워진 행을 가리키면 그 **참조 토큰 전체**가 #REF! 가 된다. 시트 접두는 남는다
        (Sheet1!B5 → Sheet1!#REF!).
      · 그 외에는 자기보다 위에서 지워진 행 수만큼 당긴다. 절대 표시($)는 유지되지만
        행 번호는 **절대여도 조정된다**($B$9 → $B$7).
      · 범위는 끝점이 아니라 **살아남은 행**으로 다시 잡는다(_shift_span 참조).
      · 문자열 리터럴 안의 좌표, 다른 시트·외부 통합문서 참조, 열 전체 범위($A:$W),
        ROW() 류는 건드리지 않는다.
      · sheets 는 통합문서의 시트 이름들 — 3D 참조를 가리는 데 쓴다(_is_3d_start).
    """
    if not formula or not deleted:
        return formula
    deleted_set = set(deleted)
    deleted_sorted = sorted(deleted_set)
    out = []
    for tok in _formula_tokens(formula, sheets):
        if tok[0] == "text":
            out.append(tok[1])
            continue
        _k, prefix, ref = tok
        if _prefix_targets_self(prefix, self_sheet, bare_self):
            new = _rewrite_one_ref(ref, deleted_sorted, deleted_set)
            ref = REF_ERROR if new is None else new
        out.append((prefix or "") + ref)
    return "".join(out)


_F_CELLISH = re.compile(r"^(?:\$?[A-Za-z]{1,3}\$?\d+|\$?\d+)$")


def _is_3d_start(formula: str, colon: int, sheets=None) -> bool:
    """formula[colon] 의 ':' 앞이 **시트 이름**(3D 참조 Data:Data2!C8 의 첫 시트)인가.

    Excel 은 Data!C2:Data!C10 을 Data!C2:'Data'!C10 으로, INDEX(…):Data!C10 은 그대로 저장한다 — 이때 ':' 뒤
    참조는 범위의 끝이라 행 삭제로 당겨야 한다. ':' 앞이 '!' 로 이어진 참조 끝이거나 ')' 같은 연산 결과면
    3D 가 아니다. 따옴표로 끝나면('A b':…) 시트 이름이다(참조는 따옴표로 끝나지 않는다). 따옴표 없는 낱말은
    셀 좌표(C2 · 5)처럼 생기지 않았고 앞에 '!' 가 없을 때만 시트 이름으로 본다(Excel 은 좌표처럼 생긴
    시트 이름을 따옴표로 감싼다)(검수 보완 2회차 F5).

    sheets(통합문서의 시트 이름들)를 주면 따옴표 없는 낱말은 **그 목록에 있을 때만** 시트 이름으로 본다.
    이름 정의(MyStart:Data!C10) · LET 변수(_xlpm.x:Data!C10)도 같은 꼴이라, 목록 없이 보면 3D 로 오인해
    범위 끝을 당기지 않았다(검수 보완 3회차 F5, Excel 정답지 대조). 저장 경로는 늘 목록을 준다."""
    j = colon - 1
    if j >= 0 and formula[j] == "'":
        return True
    k = j
    while k >= 0 and (formula[k].isalnum() or formula[k] in "_.$"):
        k -= 1
    word = formula[k + 1:j + 1]
    if not word:
        return False
    if k >= 0 and formula[k] == "!":
        return False                          # Data!C2:… — 참조 끝
    if k >= 0 and formula[k] == "]":
        # 외부 통합문서의 3D 참조([1]Foo:Data!C8) — 첫 시트는 지금 통합문서의 시트 목록에 없다. 목록만 보면
        # 'Data!C8' 을 지금 통합문서 참조로 오인해 다른 파일을 가리키는 참조를 당겼다(검수 보완 4회차).
        return True
    if _F_CELLISH.match(word):
        # 셀 좌표처럼 생긴 낱말(RNG3 · Q1)은 시트 목록에 같은 이름이 있어도 셀이다 — Excel 은 그런 시트 이름을
        # 늘 따옴표로 감싼다('Q1'!C8). 목록만 보면 범위 끝을 3D 로 오인해 당기지 않았다(검수 보완 4회차).
        return False
    if sheets is not None:
        return word.casefold() in sheets      # Excel 의 시트 이름은 대소문자를 가리지 않는다
    return True


def _formula_tokens(formula: str, sheets=None):
    """수식을 (종류, 조각) 으로 훑는다 — ('text', 글자들) 또는 ('ref', 접두, 참조).

    재작성과 순환 검사가 **같은 눈**으로 봐야 한다. 둘이 따로 훑으면 한쪽만 고쳐져
    어긋난다(실제로 순환 검사를 따로 짰다가 '자기 행'과 '자기 셀'을 혼동했다).
    문자열 리터럴은 통째로 'text' 로 넘긴다 — 그 안의 좌표는 참조가 아니다.
    """
    i, n = 0, len(formula or "")
    buf = []
    while i < n:
        ch = formula[i]
        if ch == '"':
            j = i + 1
            while j < n:
                if formula[j] == '"':
                    if j + 1 < n and formula[j + 1] == '"':
                        j += 2
                        continue
                    j += 1
                    break
                j += 1
            buf.append(formula[i:j])
            i = j
            continue
        if i == 0 or not (formula[i - 1].isalnum() or formula[i - 1] in "_.$!"):
            m = _F_TOKEN.match(formula, i)
            if (m and m.group("prefix") and i > 0 and formula[i - 1] == ":"
                    and _is_3d_start(formula, i - 1, sheets)):
                # 3D 참조(Data:Data2!C8)의 끝 시트 — Excel 은 시트 묶음 참조를 행 삭제로 고치지 않는다.
                # 'Data2!C8' 만 떼어 보면 Data2 참조로 오인해 당겼다(검수 보완 F5, 정답지 대조).
                # ':' 앞이 참조(Data!C2)나 함수 결과(INDEX(…))면 범위 연산이라 3D 가 아니다 — 끝을 당긴다.
                buf.append(m.group(0))
                i = m.end()
                continue
            if m:
                if buf:
                    yield ("text", "".join(buf))
                    buf = []
                yield ("ref", m.group("prefix"), m.group("ref"))
                i = m.end()
                continue
        if ch == "[":
            # 표 참조의 열 이름(표1[U2])은 좌표처럼 생겨도 글자다 — 짝이 맞는 ']' 까지 통째로 넘긴다.
            depth, j = 0, i
            while j < n:
                if formula[j] == "'":             # 열 이름 속 [ ] ' 앞에 붙는 표시
                    j += 1
                elif formula[j] == "[":
                    depth += 1
                elif formula[j] == "]":
                    depth -= 1
                    if not depth:
                        break
                j += 1
            buf.append(formula[i:j + 1])
            i = j + 1
            continue
        buf.append(ch)
        i += 1
    if buf:
        yield ("text", "".join(buf))


def _ref_covers(ref: str, cell: str) -> bool:
    """그 참조가 cell 을 품는가 — 단일 셀·범위·행 전체 모두."""
    p = _ref_parts(cell)
    if p is None:
        return False
    col, row = column_index_from_string(p[0]), p[1]
    parts = ref.split(":")
    a, b = _F_A1_PARTS.match(parts[0]), _F_A1_PARTS.match(parts[-1])
    if a and b:
        c1, c2 = (column_index_from_string(a.group(2)),
                  column_index_from_string(b.group(2)))
        r1, r2 = int(a.group(4)), int(b.group(4))
        return (min(c1, c2) <= col <= max(c1, c2)
                and min(r1, r2) <= row <= max(r1, r2))
    ra, rb = _F_ROW_PARTS.match(parts[0]), _F_ROW_PARTS.match(parts[-1])
    if ra and rb:                            # 행 전체 참조 — 열은 가리지 않는다
        r1, r2 = int(ra.group(2)), int(rb.group(2))
        return min(r1, r2) <= row <= max(r1, r2)
    return False


def _has_self_row_ref(formula: str, self_sheet=None, bare_self: bool = True, sheets=None) -> bool:
    """그 수식이 **자기 시트의 행**을 가리키나 — 행 삭제에 영향을 받는지의 기준.

    ROW()-1, 외부 통합문서 참조([1]X!$D:$E), 열 전체 범위($A:$W) 뿐인 수식은 행을
    지워도 그대로다. 실제 데이터의 큰 그룹들이 여기 해당해서(TextUITable 의 ROW()-1 은
    추종자가 5천 개가 넘는다) 먼저 걸러 내면 쓸데없는 일을 크게 줄인다.
    """
    if not formula:
        return False
    probe = {1, 2}
    return _rewrite_formula_rows(formula, probe, self_sheet, bare_self, sheets) != formula


def _ref_count(formula) -> int:
    return (formula or "").upper().count(REF_ERROR)


def _unshift_row(row: int, deleted_sorted: list) -> int:
    """_shift_row_num 의 거꾸로 — 삭제 뒤 번호에서 삭제 전 번호."""
    for d in deleted_sorted:
        if d <= row:
            row += 1
        else:
            break
    return row


class SaveRisks(list):
    """저장 전에 **한 번에** 물을 것 — 새로 #REF! 가 되는 수식들(목록 자체)과 아래의 것.

    항목     : {"sheet": 시트 이름 또는 None, "cell": 삭제 전 좌표 또는 '이름 X', "formula": 원래 수식}
    unmoved  : 행 삭제에 맞춰 옮겨지지 않는 범위 {("chart" | "pivot" | "sparkline", 부품, …)}
    lost     : 배열 수식이 다시 계산해 병합한 값이 남지 않는 칸 이름들('시트!C4')
    heads · rest : 첫 칸만 값으로 바뀌는 배열 수식 수와 그 나머지 칸 수(이것만으로는 묻지 않는다)
    formulas : 값으로 바뀌는 수식 수(3파일 — 물을 때 함께 적는다)
    blank    : 수식을 옮길 수 없고 계산 결과도 저장되어 있지 않아 빈 셀이 되는 칸 이름들('수식 포함' 저장)
    """

    def __init__(self, breaks=(), unmoved=(), lost=(), heads=0, rest=0, formulas=0, blank=()):
        super().__init__(breaks)
        self.unmoved, self.lost, self.blank = set(unmoved), list(lost), list(blank)
        self.heads, self.rest, self.formulas = heads, rest, formulas

    def must_ask(self) -> bool:
        return bool(len(self) or self.unmoved or self.lost or self.blank)


class RefBreaksError(Exception):
    """이대로 쓰면 수식 참조나 병합한 값을 잃는다 — 사용자에게 묻기 전에는 쓰지 않는다. breaks = SaveRisks."""

    def __init__(self, breaks):
        self.breaks = breaks if isinstance(breaks, SaveRisks) else SaveRisks(breaks)
        super().__init__("저장하기 전에 확인할 내용이 있습니다.")


def _translate(formula: str, origin: str, dest: str) -> str:
    """공유 수식 본문을 origin 자리에서 dest 자리로 옮겨 쓴다. 실패하면 None."""
    try:
        from openpyxl.formula.translate import Translator
        out = Translator("=" + formula, origin=origin).translate_formula(dest)
    except Exception:
        return None
    return out[1:] if out.startswith("=") else out


def _rewrite_rows_in_formulas(sheetdata, deleted, self_sheet, orig_of, *, breaks=None,
                              bare_self: bool = True, sheet_label=None, sheets=None) -> int:
    """행을 지운 뒤 수식 본문의 셀 참조를 다시 쓴다. _renumber_after_delete **뒤에**.

    엑셀은 행을 지우면 수식도 함께 고쳐 준다. 우리는 좌표(<c r>)만 당기고 본문은
    그대로 뒀다 — 그래서 'B3: =B2+1' 이 B2 로 당겨지면 '=B2+1' 그대로라 **순환 참조**가
    됐다. 실측으로 범위를 재 보니 367쌍 중 6개 파일·935셀이 이렇게 틀어진다.

    공유 수식은 엑셀이 하는 대로 한다 — **그룹은 유지하되 깨진 셀만 떼어낸다.**
    추종자는 주인에서 자기 자리에 맞게 유도되므로 대부분 저절로 맞는다. 유도 결과가
    정답과 다른 칸(보통 지워진 행을 직접 가리키던 한 칸)만 일반 수식으로 분리한다.

    bare_self=False · orig_of={} 이면 **다른 시트**의 수식 중 이 시트를 이름으로 가리키는
    참조만 고친다(그 시트의 칸은 움직이지 않는다 — Excel 도 그렇게 고친다).
    breaks 를 주면 **새로** #REF! 가 된 수식을 담는다({"sheet", "cell"(삭제 전 좌표),
    "formula"}). 고친 수식 수를 돌려준다.
    """
    if not deleted:
        return 0
    deleted_sorted = sorted(set(deleted))
    changed = 0

    def broke(c_el, old, new):
        nonlocal changed
        if new != old:
            changed += 1
        if breaks is None or _ref_count(new) <= _ref_count(old):
            return
        ref = orig_of.get(c_el)
        if ref is None:
            ref = c_el.get("r", "")
            if bare_self:                    # 이 시트는 당겨졌다 — 삭제 전 좌표로 알린다
                p = _ref_parts(ref)
                if p is not None:
                    ref = f"{p[0]}{_unshift_row(p[1], deleted_sorted)}"
        breaks.append({"sheet": sheet_label, "cell": ref, "formula": "=" + old})

    new_of = {}
    groups = {}
    for row_el in sheetdata:
        for c_el in row_el:
            f_el = c_el.find(_TAG_F)
            if f_el is None:
                continue
            new_of[c_el] = c_el.get("r", "")
            if f_el.get("t") == "shared" and f_el.get("si"):
                groups.setdefault(f_el.get("si"), []).append(c_el)

    done = set()
    for si, cells in groups.items():
        master = next((c for c in cells if c.find(_TAG_F).get("ref")), None)
        if master is None:
            continue                         # _repair_shared_formulas 가 처리한다
        body = (master.find(_TAG_F).text or "").strip()
        m_orig, m_new = orig_of.get(master, new_of[master]), new_of[master]
        if not _has_self_row_ref(body, self_sheet, bare_self, sheets):
            done.update(cells)               # 자리에 무관한 식(ROW() 등) — 손댈 것 없다
            continue
        new_body = _rewrite_formula_rows(body, deleted, self_sheet, bare_self, sheets)
        master.find(_TAG_F).text = new_body
        broke(master, body, new_body)
        done.add(master)
        for c_el in cells:
            if c_el is master:
                continue
            f_orig = _translate(body, m_orig, orig_of.get(c_el, new_of[c_el]))
            want = (_rewrite_formula_rows(f_orig, deleted, self_sheet, bare_self, sheets)
                    if f_orig is not None else None)
            derived = _translate(new_body, m_new, new_of[c_el])
            if want is not None and derived is not None and want != derived:
                f_el = c_el.find(_TAG_F)     # 유도로는 못 맞춘다 — 떼어낸다
                f_el.attrib.pop("t", None)
                f_el.attrib.pop("si", None)
                f_el.attrib.pop("ref", None)
                f_el.text = want
            if f_orig is not None and want is not None:
                broke(c_el, f_orig, want)
            done.add(c_el)

    for c_el, _ref in new_of.items():
        if c_el in done:
            continue
        f_el = c_el.find(_TAG_F)
        if f_el is None:
            continue
        if f_el.get("t") == "shared" and not f_el.get("ref"):
            continue                         # 추종자는 본문이 없다
        body = (f_el.text or "").strip()
        if body:
            new = _rewrite_formula_rows(body, deleted, self_sheet, bare_self, sheets)
            f_el.text = new
            broke(c_el, body, new)
    return changed


def _ref_parts(ref: str):
    """'B12' → ('B', 12). 좌표 형식이 아니면 None."""
    m = _COL_RE.match(ref or "")
    return (m.group(1), int(m.group(2))) if m else None


def _bounding_ref(refs) -> str:
    """좌표들을 모두 담는 최소 직사각형 — 'A3' 또는 'A3:A66'."""
    cols, rows = [], []
    for r in refs:
        p = _ref_parts(r)
        if p:
            cols.append(column_index_from_string(p[0]))
            rows.append(p[1])
    if not cols:
        return ""
    first = f"{get_column_letter(min(cols))}{min(rows)}"
    last = f"{get_column_letter(max(cols))}{max(rows)}"
    return first if first == last else f"{first}:{last}"


def _ref_in(ref: str, rng: str) -> bool:
    """ref 가 'A3:A66' 같은 범위 안에 드는가. 판단할 수 없으면 True(문제 삼지 않는다)."""
    parts = (rng or "").split(":")
    a, b, p = _ref_parts(parts[0]), _ref_parts(parts[-1]), _ref_parts(ref)
    if not (a and b and p):
        return True
    ca, cb = column_index_from_string(a[0]), column_index_from_string(b[0])
    cp = column_index_from_string(p[0])
    return (min(ca, cb) <= cp <= max(ca, cb)
            and min(a[1], b[1]) <= p[1] <= max(a[1], b[1]))


def _shift_ref_rows(ref: str, sorted_deleted) -> str:
    """'H117' / 'H117:H120' 의 행 번호를 삭제분만큼 당긴다 — 셀 좌표와 같은 규칙.

    수식의 ref 는 **그 수식이 덮는 범위**다. 배열 수식은 자기 셀을, 공유 수식은 주인과
    추종자를 담는다. 행을 지우면 <c r> 은 당겨지는데 이 속성이 그대로 남아, 수식이
    자기 자리를 벗어난 범위를 가리키게 된다 — Excel 은 그런 파일을 거부한다.
    범위의 끝 행이 지워지면 끝은 살아남은 행으로 줄인다. 그대로 두면 배열 수식의 범위가 바로 아래 행까지
    덮어, Excel 이 열 때 그 칸의 값을 계산 결과로 바꾼다.
    """
    out, first = [], 0
    for i, part in enumerate((ref or "").split(":")):
        p = _ref_parts(part)
        if p is None:
            return ref                     # 모르는 모양 — 건드리지 않는다
        col, rn = p
        rn -= bisect.bisect_right(sorted_deleted, rn) if i else bisect.bisect_left(sorted_deleted, rn)
        first = max(first, rn)             # 끝이 시작보다 위로 가지 않게
        out.append(f"{col}{first}")
    return out[0] if len(set(out)) == 1 else ":".join(out)      # 한 칸만 남으면 Excel 처럼 B2 로 적는다


def _cell_sort_key(c_el):
    p = _ref_parts(c_el.get("r", ""))
    return (p[1], column_index_from_string(p[0])) if p else (0, 0)


def _shared_formula_cells(sheetdata):
    """기존 행·셀 순회에서 찾는 첫 번째 직계 수식만 문서 순서로 내보낸다."""
    for formula in sheetdata.iter(_TAG_F):
        if formula.get("t") != "shared":
            continue
        cell = formula.getparent()
        row = cell.getparent()
        if row is not None and row.getparent() is sheetdata and cell.find(_TAG_F) is formula:
            yield cell, formula


def _shared_groups(sheetdata) -> dict:
    """바꾸기 **전** 공유 수식 그룹 — si → {주인 좌표, 수식 본문, (셀, 원래 좌표)들}.

    엑셀은 같은 모양의 수식을 한 번만 적는다.

        <c r="B4"><f t="shared" ref="B4:B16" si="0">ROW()-1</f><v>3</v></c>   주인
        <c r="B5"><f t="shared" si="0"/><v>4</v></c>                          추종자

    추종자는 본문이 없다. 주인을 보고 자기 자리에 맞게 옮겨 쓴다. 그래서 **주인이
    사라지면 추종자는 읽을 수 없는 셀**이 되고 Excel 이 파일을 거부한다.

    바꾸기 **전에** 잡아 두는 이유: 주인 셀을 덮어쓰거나 그 행을 지우고 나면 수식
    본문을 되살릴 방법이 없다. 원래 좌표도 함께 남긴다 — 행을 지우면 좌표가 당겨지는데,
    수식을 옮겨 쓸 때는 **당기기 전 좌표**를 기준으로 해야 본문이 그대로 나온다.
    """
    groups: dict = {}
    for c_el, f_el in _shared_formula_cells(sheetdata):
        si = f_el.get("si")
        if si is None:
            continue
        g = groups.setdefault(si, {"origin": None, "formula": None, "cells": []})
        g["cells"].append((c_el, c_el.get("r", "")))
        if f_el.get("ref"):
            g["origin"] = c_el.get("r", "")
            g["formula"] = (f_el.text or "").strip()
    return groups


def _drop_shared_formula(c_el) -> None:
    """<f> 를 떼고 캐시 값(<v>)만 남긴다 — 수식은 잃지만 셀 값과 파일은 지킨다."""
    f_el = c_el.find(_TAG_F)
    if f_el is not None:
        c_el.remove(f_el)


def _make_plain_formula(c_el, body: str) -> None:
    """공유 수식을 평범한 수식으로 되돌린다(혼자 남았을 때)."""
    f_el = c_el.find(_TAG_F)
    if f_el is None:
        return
    f_el.attrib.pop("t", None)
    f_el.attrib.pop("si", None)
    f_el.attrib.pop("ref", None)
    f_el.text = body


def _promote_shared_master(cells, group, orig_of):
    """남은 셀 하나를 새 주인으로 올린다. 못 하면 None.

    수식 본문은 주인 자리 기준으로 적혀 있으므로, 새 주인 자리로 **옮겨 써야** 한다
    (B2 를 가리키던 상대 참조는 다섯 칸 아래에서 B7 이 된다). 좌표는 둘 다 '당기기 전'
    것을 쓴다 — 그래야 원래 파일에서 그 셀이 가졌을 수식과 같아진다.
    """
    if not group.get("formula") or not group.get("origin"):
        return None
    target = min(cells, key=_cell_sort_key)
    dest = orig_of.get(target) or target.get("r", "")
    try:
        from openpyxl.formula.translate import Translator
        text = Translator("=" + group["formula"],
                          origin=group["origin"]).translate_formula(dest)
    except Exception:
        log.warning("공유 수식을 새 주인 자리로 옮겨 쓰지 못했습니다: %s → %s",
                    group.get("origin"), dest, exc_info=True)
        return None
    f_el = target.find(_TAG_F)
    f_el.text = text[1:] if text.startswith("=") else text
    f_el.set("ref", target.get("r", ""))
    return target


def _repair_shared_formulas(sheetdata, groups) -> None:
    """공유 수식을 Excel 이 받아들이는 상태로 되돌린다. 바꾼 **뒤에** 부른다.

    실사용에서 둘 다 터졌다(40_Build 두 파일이 열리지 않았다).

      1. **주인이 사라졌다.** 병합이 주인 셀을 값으로 덮으면 추종자가 고아가 된다
         (Data_MiniGameRoulette_CS.xlsx: si=2 추종자 3개). 남은 셀 하나를 새 주인으로
         올린다. 옮겨 쓸 수 없으면 <f> 를 떼어 **값만 남긴다** — 수식은 잃어도 파일은
         열린다.

      2. **주인의 ref 가 자기를 안 담는다.** 행을 지우면 <c r> 은 당겨지는데 ref 는
         그대로 남는다(Data_TextUITable_CS.xlsm: 주인 A5250 의 ref 가 A5251:A5314).
         ref 는 주인 자신과 살아남은 추종자를 모두 담아야 한다.

    값은 건드리지 않는다 — <v> 의 캐시 값은 그대로다.
    """
    if not groups:
        return
    orig_of = {c_el: orig for g in groups.values() for c_el, orig in g["cells"]}

    live: dict = {}
    for c_el, f_el in _shared_formula_cells(sheetdata):
        si = f_el.get("si")
        if si:
            live.setdefault(si, []).append(c_el)

    for si, cells in live.items():
        group = groups.get(si, {"origin": None, "formula": None, "cells": []})
        master = next((c for c in cells if c.find(_TAG_F).get("ref")), None)
        if master is None:
            master = _promote_shared_master(cells, group, orig_of)
            if master is None:
                for c_el in cells:
                    _drop_shared_formula(c_el)
                continue
        if len(cells) == 1:
            body = (master.find(_TAG_F).text or "").strip()
            if body:
                _make_plain_formula(master, body)   # 혼자면 공유할 이유가 없다
            else:
                _drop_shared_formula(master)
            continue
        master.find(_TAG_F).set(
            "ref", _bounding_ref([c.get("r", "") for c in cells]))


def _index_sheet(sheetdata, patches):
    """행은 모두 색인하고, 기존 셀은 덮어쓸 좌표만 남긴다."""
    existing: dict[str, etree._Element] = {}
    row_map: dict[int, etree._Element] = {}
    for row_el in sheetdata:
        row_map[int(row_el.get("r", 0))] = row_el
        if not patches:
            continue
        for c_el in row_el:
            ref = c_el.get("r", "")
            if ref and ref in patches:
                existing[ref] = c_el
    return existing, row_map


def _delete_rows(sheetdata, row_map, delete_row_nums) -> set:
    """지정 행(<row>)을 제거하고 실제 삭제된 행 번호 집합을 반환."""
    deleted: set[int] = set()
    for row_num in delete_row_nums:
        row_el = row_map.get(row_num)
        if row_el is not None:
            sheetdata.remove(row_el)
            deleted.add(row_num)
    return deleted


def _apply_patches(sheetdata, existing, row_map, patches, patch_styles, patch_kinds=None, keep=frozenset()):
    """기존 셀 덮어쓰기(빈값이면 <c> 제거) 또는 없는 셀/행 신규 생성.

    patch_kinds: {좌표: 소스 칸 종류} — 값을 소스 칸과 같은 종류로 쓴다(_set_cell_value).
    keep: 수식을 그대로 두고 저장된 결과만 바꿀 좌표들."""
    kinds = patch_kinds or {}
    for ref, new_val in patches.items():
        m = _COL_RE.match(ref)
        if not m:
            continue
        row_num = int(m.group(2))
        if ref in existing:
            c_el = existing[ref]
            if not _writes_value(new_val, kinds.get(ref)) and ref not in keep:
                parent = c_el.getparent()   # 빈값 패치 → <c> 요소 자체 제거
                if parent is not None:
                    parent.remove(c_el)
            else:
                _set_cell_value(c_el, new_val, kinds.get(ref), **({"keep": True} if ref in keep else {}))
                if patch_styles and ref in patch_styles:
                    c_el.set("s", str(patch_styles[ref]))
            continue
        # 대상 셀 없음 — 필요하면 행부터 만들고 셀 추가(열 순서 유지)
        row_el = row_map.get(row_num)
        if row_el is None:
            row_el = etree.SubElement(sheetdata, _TAG_ROW)
            row_el.set("r", str(row_num))
            row_map[row_num] = row_el
            sheetdata[:] = sorted(sheetdata, key=lambda e: int(e.get("r", 0)))
        if _writes_value(new_val, kinds.get(ref)):
            c_el = etree.SubElement(row_el, _TAG_C)
            c_el.set("r", ref)
            _set_cell_value(c_el, new_val, kinds.get(ref))
            if patch_styles and ref in patch_styles:
                c_el.set("s", str(patch_styles[ref]))
            row_el[:] = sorted(row_el, key=lambda e: column_index_from_string(
                _COL_RE.match(e.get("r", "A1")).group(1)))


def _written_text(row_map, ref):
    """방금 쓴 칸의 글자. 칸이 없으면 "", 글자가 아닌 값(숫자 · 날짜 · 참거짓 · 오류)이면 None."""
    row_el = row_map.get(int(_COL_RE.match(ref).group(2)))
    c_el = next((c for c in (row_el if row_el is not None else ()) if c.get("r") == ref), None)
    if c_el is None:
        return ""
    return row_shift._col_name(_inline_text(c_el.find(_TAG_IS))) if c_el.get("t") == "inlineStr" else None


def _cell_has_value(c_el) -> bool:
    if c_el.find(_TAG_F) is not None:
        return True
    v_el = c_el.find(_TAG_V)
    if v_el is not None and (v_el.text or "").strip():
        return True
    return c_el.find(_TAG_IS) is not None


def _row_has_value(row_el) -> bool:
    """그 행에 **보이는 값**이 있나 — <c> 가 있는 것만으로는 부족하다.

    서식만 주고 값은 없는 셀이 꼬리에 남아 있는 파일이 흔하다(실측:
    Data_TextPCSkillTable_CS.xlsm 은 값 있는 마지막 행이 4166인데 <c> 는 4560행까지
    있다). 그걸 데이터로 세면 새 행이 빈 행 394개 **아래**에 붙는다 — 비교에 쓰는
    로더가 보는 마지막 행과 같은 기준으로 세야 한다.
    """
    return any(_cell_has_value(c_el) for c_el in row_el)


def _array_areas(sheetdata) -> list:
    """여러 칸을 채우는 배열 수식 · 데이터 표의 범위 [(열 문자, 첫 행, 열 문자, 끝 행)]."""
    refs = [f.get("ref") for f in sheetdata.iter(_TAG_F) if f.get("t") in ("array", "dataTable")]
    return [a for a in map(row_shift._parse_area, filter(None, refs)) if a and a[0] and a[:2] != a[2:]]


def _array_cells(sheetdata, added) -> list:
    """새 행에 쓴 칸 가운데 배열 수식 범위에 든 것 [(행, 열)] (0부터). 결과가 빈 글자인 칸은 비어 보여서 그 자리에
    새 행이 붙는데, Excel 이 열 때 다시 계산해 쓴 값이 사라진다."""
    if not added:
        return []
    boxes = [(r1, column_index_from_string(c1), r2, column_index_from_string(c2))
             for c1, r1, c2, r2 in _array_areas(sheetdata)]
    return [(row - 1, c - 1) for row, cols in added for c in cols
            if any(r1 <= row <= r2 and c1 <= c <= c2 for r1, c1, r2, c2 in boxes)]


def _append_slot(sheetdata, insert_rows, floor=0) -> tuple:
    """({행 번호: <row>}, 새 행이 붙을 첫 행 번호) — 값이 있는 마지막 행 다음.

    floor = 이번에 값을 병합한 마지막 행. 빈 행을 병합해 값이 모두 비워졌어도 그 행은 병합한 결과이므로 새 행으로
    채우지 않는다(소스의 빈 행이 사라지고, 저장 검증이 멀쩡한 병합을 막았다).

    마지막 행에서 아래로 병합한 칸(여러 줄로 합친 비고 등)에 새 값이 들어가면 병합에 가려 Excel 에 보이지 않는다.
    그런 병합은 끝난 다음 행부터 붙인다. 열 전체를 병합했으면 아래에 자리가 없으므로 그대로 이어 붙인다(저장을
    막지 않는다). 병합 칸은 이미 행 삭제에 맞춰 당겨져 있어야 한다."""
    by_num = {}
    for row_el in sheetdata:
        try:
            by_num[int(row_el.get("r", 0))] = row_el
        except (TypeError, ValueError):
            continue
    slot = max((n for n, el in by_num.items() if _row_has_value(el)), default=0)
    slot = max(slot, floor) + 1
    cols = {c[0] + 1 for cells in insert_rows for c in cells if c[1]}
    for c1, r1, c2, r2 in sorted(row_shift.merges_from(sheetdata.getparent(), slot), key=lambda a: a[1]):
        if (r1 < slot <= r2 and r2 + len(insert_rows) <= row_shift.MAX_ROW
                and any(column_index_from_string(c1) <= c <= column_index_from_string(c2) for c in cols)):
            slot = r2 + 1
    return by_num, slot


def _last_patched(patches, deleted) -> int:
    """값을 병합한 마지막 행 번호 — 지운 행만큼 당긴 뒤의 좌표."""
    gone, dead = sorted(deleted), set(deleted)
    rows = {int(m.group(2)) for m in map(_COL_RE.match, patches) if m}
    return max((_shift_row_num(r, gone, dead) for r in rows - dead), default=0)


def _append_rows(sheetdata, insert_rows, insert_kinds=None, floor=0) -> list:
    """실제 셀이 있는 마지막 행 다음부터 새 행을 추가 → [(행 번호, [값을 쓴 열 번호(1부터)])].

    새 행은 **셀이 있는** 마지막 행 다음에 놓는다. 그런데 그 자리에 빈 <row> 요소가
    이미 있을 수 있다 — 엑셀이 서식만 준 행을 그렇게 남긴다(실측:
    Data_RewardGroup_CS.xlsx 는 셀이 있는 행이 423개인데 <row> 는 1207개다).
    예전엔 빈 행을 무시하고 새로 만들어 **같은 번호의 <row> 가 둘** 생겼고, 순서도
    뒤집혔다(…1207, 424, 425…). 엑셀은 그런 파일을 거부한다.
    그래서 그 번호에 행이 이미 있으면 **그 행에 채워 넣는다.**

    insert_kinds: 새 행마다 {열: 소스 칸 종류} — insert_rows 와 같은 순서. floor 는 _append_slot 참고.
    """
    if not insert_rows:
        return []
    added = []
    by_num, next_row = _append_slot(sheetdata, insert_rows, floor)
    if next_row + len(insert_rows) - 1 > row_shift.MAX_ROW:
        raise explained(ValueError(f"시트의 최대 행 수({row_shift.MAX_ROW:,}행)를 초과하여 새 행을 추가할 수 없습니다. "
                                   "원본 파일은 변경되지 않았습니다."))
    for i, cells in enumerate(insert_rows):
        kinds = insert_kinds[i] if (insert_kinds and i < len(insert_kinds)) else {}
        row_el = by_num.get(next_row)
        if row_el is None:
            row_el = etree.SubElement(sheetdata, _TAG_ROW)
            row_el.set("r", str(next_row))
            by_num[next_row] = row_el
        # 그 행에 이미 있는 <c>(서식만 준 빈 칸)를 다시 쓴다 — 새로 만들면 같은
        # 좌표의 셀이 둘 생기고 엑셀이 파일을 거부한다.
        by_col = {}
        written = []
        for c_el in row_el:
            m = _COL_RE.match(c_el.get("r", ""))
            if m:
                by_col[column_index_from_string(m.group(1)) - 1] = c_el
        for cell in sorted(cells, key=lambda x: x[0]):
            col_idx, val = cell[0], cell[1]
            dst_s = cell[2] if len(cell) > 2 else None
            if not _writes_value(val, kinds.get(col_idx)):
                continue
            c_el = by_col.get(col_idx)
            if c_el is None:
                c_el = etree.SubElement(row_el, _TAG_C)
                by_col[col_idx] = c_el
            c_el.set("r", _cell_ref(next_row - 1, col_idx))
            _set_cell_value(c_el, val, kinds.get(col_idx))
            if dst_s is not None:
                c_el.set("s", str(dst_s))
            written.append(col_idx + 1)
        row_el[:] = sorted(row_el, key=lambda e: column_index_from_string(
            _COL_RE.match(e.get("r", "A1")).group(1)))
        added.append((next_row, written))
        next_row += 1
    sheetdata[:] = sorted(sheetdata, key=lambda e: int(e.get("r", 0)))
    return added


def _delete_columns(sheetdata, delete_col_letters):
    """지정 열 문자에 속하는 <c> 요소를 모든 행에서 제거."""
    if not delete_col_letters:
        return
    for row_el in sheetdata:
        to_remove = [
            c_el for c_el in row_el
            if (m := _COL_RE.match(c_el.get("r", ""))) and m.group(1) in delete_col_letters
        ]
        for c_el in to_remove:
            row_el.remove(c_el)


def _renumber_after_delete(sheetdata, deleted):
    """VBA .Delete처럼, 삭제된 행 번호만큼 아래 행들을 위로 당겨 빈 행 번호를 없앤다."""
    if not deleted:
        return
    sorted_deleted = sorted(deleted)
    for row_el in sheetdata:
        rn = int(row_el.get("r", 0))
        offset = sum(1 for d in sorted_deleted if d < rn)
        if offset > 0:
            new_rn = rn - offset
            row_el.set("r", str(new_rn))
            for c_el in row_el:
                m = _COL_RE.match(c_el.get("r", ""))
                if m:
                    c_el.set("r", f"{m.group(1)}{new_rn}")
    # 수식의 ref 도 같이 당긴다. 셀만 당기고 두면 배열 수식이 자기 자리를 벗어난
    # 범위를 가리켜 Excel 이 파일을 거부한다(실측: Data_Illustration_C.xlsx 의
    # <c r="H116"><f t="array" ref="H117">). 범위 끝이 어디에 있든 같은 규칙으로 센다.
    # 공유 수식 ref 는 _repair_shared_formulas 가 실제 그룹 범위로 다시 잡는다.
    for row_el in sheetdata:
        for c_el in row_el:
            f_el = c_el.find(_TAG_F)
            if f_el is not None and f_el.get("ref"):
                if f_el.get("t") == "dataTable":
                    _check_table_head(f_el.get("ref"), deleted)
                f_el.set("ref", _shift_ref_rows(f_el.get("ref"), sorted_deleted))
                if f_el.get("t") == "dataTable":
                    _shift_table_inputs(f_el, deleted, sorted_deleted)


def _check_table_head(ref, deleted) -> None:
    """데이터 표의 바로 위 행(수식 · 입력 값)만 지우는 저장을 막는다. 그 자리에 올라온 행을 수식으로 읽어 결과가 모두
    틀리고, 올라온 행이 입력 셀이면 Excel 이 파일을 열지 못한다(Excel 도 이 삭제를 허용하지 않는다)."""
    area = row_shift._parse_area(ref)
    if area and area[1] - 1 in deleted:
        raise row_shift.TableEditError(
            f"데이터 표({ref})의 첫 행인 {area[1] - 1}행이 삭제되어 저장할 수 없습니다.\n"
            "해당 행을 병합 준비에서 제외한 후 다시 저장하세요.\n원본 파일은 변경되지 않았습니다.")


def _shift_table_inputs(f_el, deleted, sorted_deleted) -> None:
    """데이터 표(가상 분석)의 입력 셀 r1 · r2 도 당긴다 — 두면 Excel 이 엉뚱한 칸에 값을 넣어 표 전체가 틀린 값이
    된다. 입력 셀이 지워지면 Excel 처럼 del1 · del2 로 표시한다(결과는 #REF!)."""
    for name, gone in (("r1", "del1"), ("r2", "del2")):
        at = _ref_parts(f_el.get(name) or "")
        if at is None:
            continue
        if at[1] in deleted:
            f_el.set(gone, "1")
        else:
            f_el.set(name, _shift_ref_rows(f_el.get(name), sorted_deleted))


def _patch_sheet_xml(
    data: bytes,
    patches: dict[str, str],
    insert_rows: list[list[tuple]] | None = None,
    delete_row_nums: set[int] | None = None,
    delete_col_letters: set[str] | None = None,
    patch_styles: dict[str, int] | None = None,
    self_sheet: str | None = None,
    patch_kinds: dict | None = None,
    insert_kinds: list | None = None,
    out: dict | None = None,
    sheets=None,
    typer=None,
    watch=(),
    keep=frozenset(),
) -> bytes:
    """sheet XML 을 직접 패치. 5개 단계를 순서대로 위임한다(각 단계는 별도 헬퍼).

    patches            : {cell_ref: value}          기존 셀 덮어쓰기
    insert_rows        : [[(col_idx, value[, dst_s]), ...]]  파일 끝에 새 행 추가
    delete_row_nums    : {1-based row number}        해당 <row> 요소 자체 삭제
    delete_col_letters : {'A', 'B', ...}             해당 열의 모든 <c> 삭제
    patch_styles       : {cell_ref: style_index}     병합할 소스 서식 인덱스 (덮어쓰기 셀)
    self_sheet         : 이 시트의 이름 — 수식이 자기 시트를 이름으로 가리킬 때 필요
    patch_kinds        : {cell_ref: 소스 칸 종류}    덮어쓸 값의 종류(_set_cell_value)
    insert_kinds       : [{col_idx: 소스 칸 종류}]   새 행마다, insert_rows 와 같은 순서
    out                : 주면 {"deleted": 실제로 지운 행 번호, "added": 붙인 행(_append_rows), "breaks": 새
                         #REF! 수식, "has_formula": 결과에 수식이 있나} 등을 채운다.
    typer              : 셀 종류를 모르는 소스의 값 종류를 정한다(value_types.LooseTyper). 없으면 None.
    watch              : 쓴 뒤의 글자를 알려 줄 좌표들 — out["written"] = {좌표: 글자, 비웠으면 "", 글자가 아니면 None}.
    keep               : 수식을 그대로 두고 저장된 결과만 바꿀 좌표들(FormulaSlots.keep).
    """
    insert_rows = insert_rows or []
    delete_row_nums = delete_row_nums or set()
    delete_col_letters = delete_col_letters or set()

    tree = etree.fromstring(data)
    sheetdata = tree.find(_TAG_SHEETDATA)
    if sheetdata is None:
        return data

    existing, row_map = _index_sheet(sheetdata, patches)
    # 공유 수식 그룹은 **건드리기 전에** 잡아 둔다 — 주인을 덮어쓰거나 그 행을 지우고
    # 나면 수식 본문을 되살릴 방법이 없다.
    shared = _shared_groups(sheetdata)
    heights = row_shift.Heights(tree, sheetdata) if delete_row_nums else None
    old_last = max(row_map, default=0)
    if typer is not None:
        patch_kinds, patch_styles = typer.type_patches(
            sheetdata, existing, patches, insert_rows, patch_kinds, patch_styles)
    deleted = _delete_rows(sheetdata, row_map, delete_row_nums)
    _apply_patches(sheetdata, existing, row_map, patches, patch_styles, patch_kinds, keep)
    written = {ref: _written_text(row_map, ref) for ref in patches.keys() & set(watch)}
    # 당기기를 **삽입보다 먼저** 한다. _append_rows 는 살아남은 마지막 행 다음에
    # 번호를 붙이는데, 그 번호가 아직 '지우기 전' 공간이라 뒤이어 당기면 같이 밀린다.
    # 지운 행이 시트 **끝**에 있으면 그 밀림이 행마다 달라 번호가 겹친다 — 1..276 에서
    # 275·276 을 지우고 2행을 넣으면 275,276 이 붙은 뒤 275,275 가 됐다(실측:
    # Data_MailBox_CS.xlsx, 엑셀이 거부). 가운데를 지울 때는 밀림이 모두 같아 우연히
    # 맞아떨어졌던 것이라 오래 드러나지 않았다.
    _renumber_after_delete(sheetdata, deleted)
    if deleted:
        row_shift._shift_merges(tree, row_shift.Deleted(deleted))  # 새 행의 자리가 병합 칸에 달렸다(_append_slot)
    floor = _last_patched(patches, deleted) if insert_rows else 0
    if typer is not None and insert_rows:
        insert_rows, insert_kinds = typer.type_inserts(sheetdata, insert_rows, insert_kinds, floor)
    added = _append_rows(sheetdata, insert_rows, insert_kinds, floor) or []
    _delete_columns(sheetdata, delete_col_letters)
    # 좌표가 다 정해진 뒤에 고친다 — ref 는 **당긴 뒤** 좌표로 써야 한다.
    # 구조를 먼저 되돌린다 — 주인이 지워진 그룹은 여기서 본문이 되살아나고, 그
    # 되살린 본문도 행 삭제에 맞춰 다시 써야 한다(반대 순서면 그 그룹만 옛 참조로 남는다).
    _repair_shared_formulas(sheetdata, shared)
    breaks = [] if out is not None else None
    _rewrite_rows_in_formulas(
        sheetdata, deleted, self_sheet,
        {c: o for g in shared.values() for c, o in g["cells"]},
        breaks=breaks, sheet_label=self_sheet, sheets=sheets)
    # 셀 밖에서 행을 가리키는 것(병합 칸·조건부 서식·유효성·링크·필터…)도 Excel 처럼 함께 당긴다.
    shifted = (row_shift.shift_sheet(tree, sheetdata, deleted, self_sheet, sheets, heights, old_last)
               if deleted else {})
    filter_grew = row_shift.grow_filter(tree, added)
    row_shift.set_dimension(tree, sheetdata,
                            bool(deleted or insert_rows or delete_col_letters))
    if out is not None:
        out["heights"] = heights
        out["shifted"] = shifted
        out["deleted"] = set(deleted)
        out["added"] = added
        out["filter_grew"] = filter_grew
        out["blocks"] = (row_shift.merges_from(tree, 1) + _array_areas(sheetdata)
                         if (added or deleted) and tree.find(f"{{{_NS}}}tableParts") is not None else [])
        out["array_cells"] = _array_cells(sheetdata, added)
        out["breaks"] = breaks
        out["written"] = written
        out["has_formula"] = next(sheetdata.iter(_TAG_F), None) is not None

    return etree.tostring(tree, xml_declaration=True, encoding="UTF-8", standalone=True)
