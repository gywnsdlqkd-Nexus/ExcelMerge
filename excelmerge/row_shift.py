"""행 삭제 저장 때 셀·수식 말고 함께 움직여야 하는 것 — 병합 칸·조건부 서식·유효성·메모·링크·필터·표·그림.

xlsx_writer 는 <c> 좌표와 수식 본문만 당겼다. 그래서 7행을 지우면 8행의 메모·강조·병합 칸이
한 줄 아래의 **다른 ID** 에 붙었다(백로그 gaps-02). 규칙은 추측이 아니라 Excel 16 에서 같은 행을 지운
결과와 대조해 정했다.

  · 범위는 살아남은 행으로 줄고, 통째로 지워지면 요소를 없앤다. 한 칸만 남은 병합은 푼다.
  · 조건부 서식·유효성의 수식은 **칸마다** 다시 쓴 것과 같아야 한다. 이웃 행을 보는 규칙(B2=B1)은 지운 행
    바로 아래 칸만 #REF! 가 되므로 규칙을 그 칸만 떼어 나눈다(Excel 도 그렇게 저장한다).
  · 고칠 것이 없는 부품은 다시 쓰지 않는다(None). 모르는 모양은 건드리지 않는다.
"""
import bisect
import html
import io
import posixpath
import re
import uuid
from copy import deepcopy

from lxml import etree

from .colref import column_index_from_string, get_column_letter
from .logutil import log

_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_XM = "http://schemas.microsoft.com/office/excel/2006/main"
_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_XR_UID = "{http://schemas.microsoft.com/office/spreadsheetml/2014/revision}uid"
MAX_ROW = 1048576
_EMU_PT, _EMU_PX = 12700, 9525
# 이웃 행을 보는 규칙은 지운 행마다 갈라진다. 지운 묶음이 아주 많으면 규칙이 끝없이 늘어 파일을 못 쓰게
# 되므로, 이만큼을 넘으면 나누지 않고 첫 칸 기준으로 한 번만 고친다.
_MAX_GROUPS = 500
_MAX_SEGMENTS = 20000

_AREA_RE = re.compile(r"^\$?([A-Za-z]{1,3})?\$?(\d+)(?::\$?([A-Za-z]{1,3})?\$?(\d+))?$")
_CELL = re.compile(r"([A-Z]+)(\d+)")


def _q(name, ns=_NS):
    return f"{{{ns}}}{name}"


def _local(el) -> str:
    return el.tag.rsplit("}", 1)[-1] if isinstance(el.tag, str) else ""


def _outside(root, *tags) -> list:
    """sheetData 밖의 요소만 — 칸이 수십만 개인 시트에서 셀을 다시 훑지 않는다."""
    return [el for child in root if child.tag != _q("sheetData") for el in child.iter(*tags)]


class Deleted:
    """지운 행 번호 묶음 — 번호 당기기와 '다음/앞 살아남은 행' 을 행 수와 무관하게 답한다."""

    def __init__(self, rows):
        self.rows = sorted(set(rows))
        self.blocks = []                          # 이어진 지운 구간 [시작, 끝]
        for r in self.rows:
            if self.blocks and self.blocks[-1][1] == r - 1:
                self.blocks[-1][1] = r
            else:
                self.blocks.append([r, r])
        self._starts = [b[0] for b in self.blocks]

    def _block(self, r):
        i = bisect.bisect_right(self._starts, r) - 1
        return self.blocks[i] if i >= 0 and r <= self.blocks[i][1] else None

    def __contains__(self, r):
        return self._block(r) is not None

    def shift(self, r) -> int:
        """삭제 뒤 번호(지워지지 않은 행 기준)."""
        return r - bisect.bisect_left(self.rows, r)

    def up(self, r) -> int:
        b = self._block(r)
        return b[1] + 1 if b else r

    def down(self, r) -> int:
        b = self._block(r)
        return b[0] - 1 if b else r

    def span(self, lo, hi):
        """범위의 삭제 뒤 범위. 하나도 안 남으면 None. 시트 끝까지인 범위는 끝까지로 남는다."""
        a, b = self.up(lo), self.down(hi)
        if a > b:
            return None
        return self.shift(a), (MAX_ROW if hi >= MAX_ROW else self.shift(b))


# ── 범위(sqref · ref) ────────────────────────────────────────────────────────

def _parse_area(token):
    """'C2:C9' → (열1, 행1, 열2, 행2). 열 없는 행 범위는 열이 None. 모르는 모양이면 None."""
    m = _AREA_RE.match(token)
    if not m:
        return None
    c1, r1, c2, r2 = m.group(1), int(m.group(2)), m.group(3), m.group(4)
    if r2 is None:
        if c1 is None:
            return None
        c2, r2 = c1, r1
    r2 = int(r2)
    if (c1 is None) != (c2 is None):
        return None
    if c1 is not None:
        c1, c2 = c1.upper(), c2.upper()
        if column_index_from_string(c1) > column_index_from_string(c2):
            c1, c2 = c2, c1
    if r1 > r2:
        r1, r2 = r2, r1
    return c1, r1, c2, r2


def _area_text(area) -> str:
    c1, r1, c2, r2 = area
    if c1 is None:
        return f"{r1}:{r2}"
    return f"{c1}{r1}" if (c1, r1) == (c2, r2) else f"{c1}{r1}:{c2}{r2}"


def shift_sqref(sqref, dele: Deleted):
    """범위 목록을 당긴다. 하나도 안 남으면 "" . 모르는 조각은 그대로 둔다."""
    out = []
    for tok in (sqref or "").split():
        area = _parse_area(tok)
        if area is None:
            out.append(tok)
            continue
        span = dele.span(area[1], area[3])
        if span is not None:
            new = (area[0], span[0], area[2], span[1])
            out.append(tok if new == area else _area_text(new))
    return " ".join(out)


# ── 조건부 서식·유효성의 수식 ────────────────────────────────────────────────

_F_END = re.compile(r"^(\$?[A-Za-z]{1,3})?(\$?)(\d+)$")


class _Ref:
    """수식 속 참조 하나. ends = [(열 글자, 행이 절대인가, 절대 행 번호 또는 기준 행에서의 차이)]."""
    __slots__ = ("prefix", "moves", "ends")

    def __init__(self, prefix, moves, ends):
        self.prefix, self.moves, self.ends = prefix or "", moves, ends


def _parse_formula(formula, origin_row, self_sheet, bare_self, sheets):
    from . import xlsx_writer as xw
    out = []
    for tok in xw._formula_tokens(formula or "", sheets):
        if tok[0] == "text":
            out.append(tok[1])
            continue
        _k, prefix, ref = tok
        ends = []
        for part in ref.split(":"):
            m = _F_END.match(part)
            row = int(m.group(3))
            if m.group(2):
                ends.append((m.group(1) or "", True, row))
            else:
                off = row - origin_row
                if off > MAX_ROW // 2:            # 위로 넘쳐 맨 아래로 감긴 참조(A1 에서 한 줄 위)
                    off -= MAX_ROW
                ends.append((m.group(1) or "", False, off))
        out.append(_Ref(prefix, xw._prefix_targets_self(prefix, self_sheet, bare_self), ends))
    return out


def _ref_key(ref: _Ref, r, nr, dele: Deleted):
    """r 행(삭제 뒤 nr 행)의 칸이 보는 참조를 삭제 뒤 기준으로 — 절대면 행 번호, 상대면 nr 과의 차이.
    통째로 사라지면 None."""
    rows = [v if ab else r + v for _c, ab, v in ref.ends]
    if ref.moves:
        lo, hi = min(rows), max(rows)
        a, b = dele.up(lo), dele.down(hi)
        if a > b:
            return None
        a, b = dele.shift(a), dele.shift(b)
        if len(rows) == 1:
            new = [a]
        else:
            new = [a, b] if rows[0] <= rows[1] else [b, a]
    else:
        new = rows
    # 시트 위로 넘친 참조(행 < 1)는 빈 바닥 칸을 볼 뿐이라 차이를 그대로 둔다(규칙이 쓸데없이 갈라지지 않게).
    return tuple(n if ab else (v if o < 1 else n - nr)
                 for n, o, (_c, ab, v) in zip(new, rows, ref.ends))


def _formula_key(toks, r, nr, dele):
    return tuple(_ref_key(t, r, nr, dele) for t in toks if isinstance(t, _Ref))


def _render(toks, key, nr) -> str:
    out, it = [], iter(key)
    for t in toks:
        if not isinstance(t, _Ref):
            out.append(t)
            continue
        k = next(it)
        if k is None:
            out.append(t.prefix + "#REF!")
            continue
        parts = []
        for (col, ab, _v), n in zip(t.ends, k):
            row = n if ab else nr + n
            if row < 1:
                row += MAX_ROW
            elif row > MAX_ROW:
                row -= MAX_ROW
            parts.append(f"{col}{'$' if ab else ''}{row}")
        out.append(t.prefix + ":".join(parts))
    return "".join(out)


def _min_col(areas):
    cols = [column_index_from_string(a[0]) for a in areas if a[0] is not None]
    return min(cols) if len(cols) == len(areas) and cols else 1


def _split_rule(formulas, areas, dele: Deleted, own, self_sheet, sheets):
    """규칙 하나를 삭제에 맞춘다 → [(새 수식들, 새 범위들)] — 상대 관계가 같은 행끼리 한 묶음.

    own=True 면 이 규칙의 칸도 함께 당겨진다(그 시트). False 면 다른 시트라 칸은 그대로다.
    수식은 범위 전체의 왼쪽 위 칸 기준으로 적힌다(Excel 과 같다).
    """
    origin = min(a[1] for a in areas)
    col0 = _min_col(areas)
    toks = [_parse_formula(f, origin, self_sheet, own, sheets) for f in formulas]
    refs = [t for ts in toks for t in ts if isinstance(t, _Ref)]
    # 시트 끝까지인 범위는 당긴 뒤에도 끝까지다 — 아래에서 새로 들어온 행도 같은 규칙을 갖는다.
    pad = len(dele.rows) if own else 0
    ext = [(a[0], a[1], a[2], a[3] + pad if a[3] >= MAX_ROW else a[3]) for a in areas]
    lo_all, hi_all = origin, max(a[3] for a in ext)

    relative = [t for t in refs if any(not ab for _c, ab, _v in t.ends)]
    cuts = {lo_all}
    if relative:
        for a in ext:
            cuts.update((a[1], a[3] + 1))
        if own:
            for s, e in dele.blocks:
                cuts.update((s, e + 1))
        for t in relative:
            if not t.moves:
                continue
            for _c, ab, off in t.ends:
                if ab:
                    continue
                if len(t.ends) == 1:
                    for s, e in dele.blocks:
                        cuts.update((s - off, e + 1 - off))
                else:                             # 범위 끝이 지운 구간 안이면 행마다 남는 길이가 다르다
                    for d in dele.rows:
                        cuts.update((d - off, d + 1 - off))
            if len(cuts) > _MAX_SEGMENTS:
                break
    cuts = sorted(c for c in cuts if lo_all <= c <= hi_all)
    if len(cuts) > _MAX_SEGMENTS:
        cuts = [lo_all]
        relative = []
    cuts.append(hi_all + 1)

    groups = {}
    if relative:
        for lo, nxt in zip(cuts, cuts[1:]):
            hi = nxt - 1
            if own and lo in dele:
                continue
            if not any(a[1] <= hi and lo <= a[3] for a in ext):
                continue
            nr = dele.shift(lo) if own else lo
            key = tuple(_formula_key(ts, lo, nr, dele) for ts in toks)
            groups.setdefault(key, []).append((lo, hi))
    if not relative or len(groups) > _MAX_GROUPS:
        first = min((dele.up(a[1]) if own else a[1]) for a in ext
                    if not own or dele.span(a[1], a[3]) is not None)
        nr = dele.shift(first) if own else first
        groups = {tuple(_formula_key(ts, first, nr, dele) for ts in toks): None}

    out = []
    for key, segs in groups.items():
        new_areas = []
        for (c1, r1, c2, r2), (_a, _b, _c, e2) in zip(areas, ext):
            if segs is None:
                span = dele.span(r1, r2) if own else (r1, r2)
                if span is not None:
                    new_areas.append((c1, span[0], c2, span[1]))
                continue
            for lo, hi in segs:
                lo, hi = max(lo, r1), min(hi, e2)
                if lo > hi:
                    continue
                if own:
                    lo, hi = dele.shift(lo), dele.shift(hi)
                if new_areas and new_areas[-1][:1] + new_areas[-1][2:] == (c1, c2, lo - 1):
                    new_areas[-1] = (c1, new_areas[-1][1], c2, hi)
                else:
                    new_areas.append((c1, lo, c2, hi))
        if not new_areas:
            continue
        nr, col1 = min(a[1] for a in new_areas), _min_col(new_areas)
        texts = [_render(ts, k, nr) for ts, k in zip(toks, key)]
        if col1 != col0:                          # 맨 왼쪽 열의 범위가 사라지면 기준 열도 옮겨 적는다
            texts = [_translate_col(t, col0, col1, nr) for t in texts]
        out.append((texts, new_areas))
    return out


def _translate_col(formula, c0, c1, row):
    from . import xlsx_writer as xw
    new = xw._translate(formula, f"{get_column_letter(c0)}{row}", f"{get_column_letter(c1)}{row}")
    if new is None:
        log.warning("조건부 서식 수식의 기준 열을 옮기지 못했습니다: %s", formula)
        return formula
    return new


def _sqref_get(el):
    if el.get("sqref") is not None:
        return el.get("sqref")
    child = el.find(_q("sqref", _XM))
    return child.text if child is not None else None


def _sqref_set(el, text):
    if el.get("sqref") is not None:
        el.set("sqref", text)
    else:
        el.find(_q("sqref", _XM)).text = text


def _formula_nodes(rule):
    """규칙의 수식 요소들 — 기본(formula · formula1/2)과 x14 확장(xm:f)."""
    return [el for el in rule.iter() if el.tag in (
        _q("formula"), _q("formula1"), _q("formula2"), _q("f", _XM)) and el.text]


def _rewrite_cfvo(rule, dele, own, self_sheet, sheets) -> bool:
    """색조·막대·아이콘의 기준값(val="$C$24") — Excel 이 상대 참조를 허락하지 않아 나눌 일이 없다."""
    from . import xlsx_writer as xw
    changed = False
    for el in rule.iter(_q("cfvo")):
        val = el.get("val")
        if val:
            new = xw._rewrite_formula_rows(val, dele.rows, self_sheet, own, sheets)
            if new != val:
                el.set("val", new)
                changed = True
    return changed


def _rewrite_container(box, dele, own, self_sheet, sheets, is_dv):
    """conditionalFormatting / dataValidation 하나. (바뀌었나, 나뉘었나) — 다 지워졌으면 요소를 뺀다."""
    sqref = _sqref_get(box)
    areas = [_parse_area(t) for t in (sqref or "").split()]
    if not areas or None in areas:
        return False, False                       # 모르는 모양 — 건드리지 않는다
    if own and all(dele.span(a[1], a[3]) is None for a in areas):
        _remove(box)
        return True, False

    changed = False
    rules = [box] if is_dv else [el for el in box if _local(el) == "cfRule"]
    clones, moved = [], []
    for idx, rule in enumerate(rules):
        if not is_dv:
            changed |= _rewrite_cfvo(rule, dele, own, self_sheet, sheets)
        nodes = _formula_nodes(rule)
        parts = _split_rule([n.text for n in nodes], areas, dele, own, self_sheet, sheets)
        if len(parts) == 1:
            for n, text in zip(nodes, parts[0][0]):
                if n.text != text:
                    n.text = text
                    changed = True
            continue
        moved.append(rule)
        for i, (texts, new_areas) in enumerate(parts):
            clone = deepcopy(box)
            clone.tail = None
            keep = clone
            if not is_dv:
                c_rules = [el for el in clone if _local(el) == "cfRule"]
                keep = c_rules[idx]
                for el in c_rules:
                    if el is not keep:
                        clone.remove(el)
            for n, text in zip(_formula_nodes(keep), texts):
                n.text = text
            _sqref_set(clone, " ".join(map(_area_text, new_areas)))
            if i:                                 # 고유 번호는 겹치면 안 된다
                for el in clone.iter():
                    if isinstance(el.tag, str) and _XR_UID in el.attrib:
                        del el.attrib[_XR_UID]
                if keep.tag == _q("cfRule", _X14) and keep.get("id"):
                    keep.set("id", "{" + str(uuid.uuid4()).upper() + "}")
            clones.append(clone)

    if own:
        new = shift_sqref(sqref, dele)
        if new != " ".join(sqref.split()):
            _sqref_set(box, new)
            changed = True
    if moved:                                     # 나뉜 규칙은 새 요소로 나가고, 나머지만 원래 자리에 남는다
        for clone in reversed(clones):
            box.addnext(clone)
        if len(moved) == len(rules):
            _remove(box)
        else:
            for rule in moved:
                box.remove(rule)
    return changed or bool(moved), bool(moved)


def _remove(el):
    """요소를 뺀다 — 뒤에 붙은 글자(tail)는 앞으로 넘겨 남긴다."""
    parent = el.getparent()
    if el.tail and el.tail.strip():
        prev = el.getprevious()
        if prev is not None:
            prev.tail = (prev.tail or "") + el.tail
        else:
            parent.text = (parent.text or "") + el.tail
    parent.remove(el)


def _renumber_priorities(root):
    """나뉜 규칙들의 우선순위를 겹치지 않게 다시 매긴다(원래 순서 유지, 기본·x14 가 한 번호를 함께 쓴다)."""
    rules = []
    for el in _outside(root, _q("cfRule"), _q("cfRule", _X14)):
        try:
            rules.append((int(el.get("priority")), el))
        except (TypeError, ValueError):
            continue
    rules.sort(key=lambda t: t[0])
    for i, (_p, el) in enumerate(rules, 1):
        el.set("priority", str(i))


def _drop_if_empty(box, child_name):
    """안쪽이 다 지워진 묶음 요소를 뺀다(빈 mergeCells·hyperlinks 는 Excel 이 거부한다). 남으면 count 를 맞춘다."""
    if box is None or box.getparent() is None:
        return
    left = [el for el in box if _local(el) == child_name]
    if left:
        if box.get("count") is not None:
            box.set("count", str(len(left)))
        return
    parent = box.getparent()
    _remove(box)
    if _local(parent) in ("ext", "extLst") and not any(isinstance(c.tag, str) for c in parent):
        grand = parent.getparent()
        _remove(parent)
        if _local(grand) == "extLst" and not any(isinstance(c.tag, str) for c in grand):
            _remove(grand)


def _rewrite_rules(root, dele, own, self_sheet, sheets) -> bool:
    """시트 하나의 조건부 서식과 유효성(기본 + x14 확장)."""
    changed = split = False
    for tag, is_dv in ((_q("conditionalFormatting"), False), (_q("conditionalFormatting", _X14), False),
                       (_q("dataValidation"), True), (_q("dataValidation", _X14), True)):
        parents = []
        for box in _outside(root, tag):
            if box.getparent() not in parents:
                parents.append(box.getparent())
            if is_dv and not own:
                changed |= _rewrite_other_dv(box, dele, self_sheet, sheets)
                continue
            c, s = _rewrite_container(box, dele, own, self_sheet, sheets, is_dv)
            changed |= c
            split |= s
        for parent in parents:
            if parent is not root:
                _drop_if_empty(parent, _local_name(tag))
    if split:
        _renumber_priorities(root)
    return changed


def _local_name(tag) -> str:
    return tag.rsplit("}", 1)[-1]


def _rewrite_other_dv(box, dele, self_sheet, sheets) -> bool:
    """**다른 시트**의 유효성이 이 시트를 가리키는 참조 — 적힌 글자(첫 칸 기준)만 고친다.
    Excel 이 여기서만 칸마다 나누지 않는다(실측: Data!3행을 지우면 'E2>Data!C3' 이 통째로 #REF!)."""
    from . import xlsx_writer as xw
    changed = False
    for n in _formula_nodes(box):
        new = xw._rewrite_formula_rows(n.text, dele.rows, self_sheet, False, sheets)
        if new != n.text:
            n.text = new
            changed = True
    return changed


def rewrite_other_rules(data: bytes, deleted, self_sheet, sheets=None):
    """다른 시트의 조건부 서식·유효성 중 self_sheet 를 가리키는 것을 고친다. 바뀐 것이 없으면 None."""
    if not deleted or not self_sheet:
        return None
    tail = data[data.rfind(b"sheetData") + 1:]    # 규칙은 모두 sheetData 뒤에 있다
    if b"formula" not in tail and b":f>" not in tail:
        return None
    if not any(ch in self_sheet for ch in "&<>'\"") and self_sheet.encode("utf-8") not in tail:
        return None                               # 이 시트 이름이 없다 — 파싱하지 않는다
    root = etree.fromstring(data)
    if not _rewrite_rules(root, Deleted(deleted), False, self_sheet, sheets):
        return None
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


# ── 고친 시트의 나머지 ───────────────────────────────────────────────────────

def _shift_items(root, box_name, item_name, attr, dele) -> None:
    """범위를 가진 목록 요소(hyperlinks · protectedRanges …) — 당기고, 통째로 지워진 것은 뺀다."""
    box = root.find(_q(box_name))
    if box is None:
        return
    for el in list(box.findall(_q(item_name))):
        if el.get(attr) is None:
            continue
        new = shift_sqref(el.get(attr), dele)
        if new:
            el.set(attr, new)
        else:
            _remove(el)
    _drop_if_empty(box, item_name)


def _shift_merges(root, dele) -> None:
    """새 행을 붙이기 **전에** 부른다 — 새 행의 자리가 병합 칸에 달렸다(xlsx_writer._append_slot)."""
    box = root.find(_q("mergeCells"))
    if box is None:
        return
    for el in list(box.findall(_q("mergeCell"))):
        new = shift_sqref(el.get("ref"), dele)
        if new and (":" in new or ":" not in (el.get("ref") or "")):
            el.set("ref", new)
        else:                                     # 사라졌거나 한 칸만 남았다 — 병합을 푼다
            _remove(el)
    _drop_if_empty(box, "mergeCell")


def _shift_sort(parent, dele) -> None:
    sort = parent.find(_q("sortState")) if parent is not None else None
    if sort is None:
        return
    new = shift_sqref(sort.get("ref"), dele)
    if not new:
        _remove(sort)
        return
    sort.set("ref", new)
    for el in list(sort):
        if isinstance(el.tag, str) and el.get("ref"):
            new = shift_sqref(el.get("ref"), dele)
            if new:
                el.set("ref", new)
            else:
                _remove(el)
    if not any(isinstance(el.tag, str) for el in sort):
        _remove(sort)


def _shift_filter(root, sheetdata, dele) -> bool:
    """시트의 자동 필터. 머리글 행이 지워지면 Excel 처럼 필터를 푼다 — 그때 True."""
    af = root.find(_q("autoFilter"))
    if af is None:
        return False
    area = _parse_area(af.get("ref") or "")
    if area is None:
        return False
    if area[1] not in dele:
        af.set("ref", shift_sqref(af.get("ref"), dele))
        _shift_sort(af, dele)
        return False
    _remove(af)
    pr = root.find(_q("sheetPr"))
    if pr is not None and pr.get("filterMode") in ("1", "true"):
        # 걸러 숨긴 행은 필터가 없으면 다시 펼 방법이 없다 — Excel 도 함께 펼친다.
        del pr.attrib["filterMode"]
        span = dele.span(area[1], area[3])
        for row_el in sheetdata if span else ():
            if span[0] <= int(row_el.get("r", 0)) <= span[1] and row_el.get("hidden"):
                del row_el.attrib["hidden"]
    return True


def _shift_breaks(root, dele) -> None:
    """쪽 나누기 id=n 은 n+1 행 **위**다 — 그 행이 지워지면 나누기도 사라진다."""
    box = root.find(_q("rowBreaks"))
    if box is None:
        return
    for el in list(box.findall(_q("brk"))):
        try:
            below = int(el.get("id")) + 1
        except (TypeError, ValueError):
            continue
        new = 0 if below in dele else dele.shift(below) - 1
        if new > 0:
            el.set("id", str(new))
        else:
            _remove(el)
    left = box.findall(_q("brk"))
    if box.get("manualBreakCount") is not None:
        box.set("manualBreakCount", str(sum(el.get("man") in ("1", "true") for el in left)))
    _drop_if_empty(box, "brk")


def _shift_views(root, dele, old_last, new_last) -> None:
    """고정 틀은 지운 만큼 줄이고(최소 1행), 스크롤·선택은 데이터가 줄어 화면 밖이 될 때만 끌어온다."""
    def clamp(ref, floor=1):
        area = _parse_area(ref or "")
        if area is None or area[0] is None or not new_last < area[1] <= old_last:
            return None
        return f"{area[0]}{max(new_last, floor, 1)}"

    for view in _outside(root, _q("sheetView")):
        top = _parse_area(view.get("topLeftCell") or "A1")
        pane = view.find(_q("pane"))
        frozen = pane is not None and pane.get("state") in ("frozen", "frozenSplit")
        floor = 1
        if frozen and pane.get("ySplit") and top is not None:
            rows = int(float(pane.get("ySplit")))
            gone = bisect.bisect_right(dele.rows, top[1] + rows - 1) - bisect.bisect_left(dele.rows, top[1])
            first = dele.shift(dele.up(top[1]))
            left = max(1, rows - gone)
            floor = first + left
            corner = _parse_area(pane.get("topLeftCell") or "")
            if gone:
                pane.set("ySplit", str(left))
                if corner is not None:
                    pane.set("topLeftCell", f"{corner[0]}{floor}")
            if view.get("topLeftCell") and first != top[1]:
                view.set("topLeftCell", f"{top[0]}{first}")
                if corner is not None and _parse_area(pane.get("topLeftCell"))[1] < floor:
                    pane.set("topLeftCell", f"{corner[0]}{floor}")
        elif view.get("topLeftCell"):
            new = clamp(view.get("topLeftCell"))
            if new:
                view.set("topLeftCell", new)
        if pane is not None:
            new = clamp(pane.get("topLeftCell"), floor)
            if new:
                pane.set("topLeftCell", new)
        for sel in view.iter(_q("selection")):
            new = clamp(sel.get("activeCell"), floor if (sel.get("pane") or "").startswith("bottom") else 1)
            if new:
                sel.set("activeCell", new)
                sel.set("sqref", new)
                sel.attrib.pop("activeCellId", None)


def shift_sheet(root, sheetdata, deleted, self_sheet, sheets, heights, old_last) -> dict:
    """고친 시트 XML 에서 셀 밖의 것을 행 삭제에 맞춘다. 셀 좌표를 당긴 뒤에 부른다.

    → {"filter_removed": 자동 필터를 풀었나, "controls": {도형 번호: 지워졌나}}
    """
    dele = Deleted(deleted)
    new_last = max((int(r.get("r", 0)) for r in sheetdata if len(r)), default=1)
    _shift_views(root, dele, old_last, new_last)
    _shift_items(root, "protectedRanges", "protectedRange", "sqref", dele)
    filter_removed = _shift_filter(root, sheetdata, dele)
    _shift_sort(root, dele)
    _rewrite_rules(root, dele, True, self_sheet, sheets)
    _shift_items(root, "hyperlinks", "hyperlink", "ref", dele)
    _shift_breaks(root, dele)
    _shift_items(root, "ignoredErrors", "ignoredError", "sqref", dele)
    return {"filter_removed": filter_removed, "controls": _shift_controls(root, dele, heights)}


def set_dimension(root, sheetdata, force: bool) -> None:
    """<dimension ref> 를 실제 칸 범위로. force=False 면 지금 범위를 벗어난 칸이 생겼을 때만 고친다.

    openpyxl read_only 같은 읽기 도구는 이 값까지만 읽는다 — 옛 범위로 두면 붙인 새 행이 소리 없이 빠졌다.
    요소가 없던 파일에는 만들지 않는다. 행 안의 칸은 열 순서라 양 끝만 본다.
    """
    dim = root.find(_q("dimension"))
    if dim is None:
        return
    first = last = None
    cols = set()
    for row_el in sheetdata:
        if len(row_el):
            last = row_el
            if first is None:
                first = row_el
            cols.add((row_el[0].get("r") or "").rstrip("0123456789"))
            cols.add((row_el[-1].get("r") or "").rstrip("0123456789"))
    nums = [column_index_from_string(c) for c in cols if c]
    if not nums:
        if force:
            dim.set("ref", "A1")
        return
    now = (get_column_letter(min(nums)), int(first.get("r")), get_column_letter(max(nums)), int(last.get("r")))
    if not force:
        old = _parse_area(dim.get("ref") or "")
        if old is None or old[0] is None:
            return
        o1, o2 = column_index_from_string(old[0]), column_index_from_string(old[2])
        if o1 <= min(nums) and max(nums) <= o2 and old[1] <= now[1] and now[3] <= old[3]:
            return
        now = (get_column_letter(min(o1, *nums)), min(old[1], now[1]),
               get_column_letter(max(o2, *nums)), max(old[3], now[3]))
    dim.set("ref", _area_text(now))


# ── 도형·그림·컨트롤 ─────────────────────────────────────────────────────────

class Heights:
    """삭제 **전** 행 번호 기준의 행 높이 — '크기는 그대로' 도형의 아래쪽 끝을 다시 잡는 데 쓴다."""

    def __init__(self, root, sheetdata):
        fmt = root.find(_q("sheetFormatPr"))
        self.default = self._px((fmt.get("defaultRowHeight") if fmt is not None else None) or 15)
        self.rows = {}
        for row_el in sheetdata:
            if row_el.get("hidden") in ("1", "true"):
                self.rows[int(row_el.get("r", 0))] = 0
            elif row_el.get("ht"):
                self.rows[int(row_el.get("r", 0))] = self._px(row_el.get("ht"))

    @staticmethod
    def _px(points) -> int:
        try:
            return int(float(points) * 96 / 72)
        except (TypeError, ValueError):
            return 20

    def px(self, row) -> int:
        return self.rows.get(row, self.default)

    def between(self, lo, hi) -> int:
        """lo 행부터 hi 행까지의 높이 합."""
        special = [h for r, h in self.rows.items() if lo <= r <= hi]
        return sum(special) + (max(hi - lo + 1, 0) - len(special)) * self.default


def _move_anchor(frm, to, mode, dele, heights, unit):
    """도형 자리 (0부터 센 행, 행 안 위치) 두 개를 옮긴다 → (새 from, 새 to), 통째로 지워졌으면 None.

    mode: "twoCell" 칸과 함께 움직이고 크기도 바뀜 · "oneCell" 움직이기만 함 · "absolute" 화면 자리 그대로.
    unit: 1픽셀이 몇 단위인가(그림 9525 EMU, 옛 VML 1).
    """
    def move(pos):
        row, off = pos[0] + 1, pos[1]
        return (dele.shift(dele.up(row)) - 1, 0) if row in dele else (dele.shift(row) - 1, off)

    def walk(row, dist):
        """살아남은 행만 밟아 row(삭제 전 번호) 위쪽 끝에서 dist 만큼 내려간 자리."""
        row = dele.up(row)
        while dist > 0 and row < MAX_ROW:
            high = heights.px(row) * unit
            if dist < high:
                break
            dist -= high
            row = dele.up(row + 1)
        return dele.shift(row) - 1, dist

    def dist(row, pos):
        return heights.between(row, pos[0]) * unit + pos[1]

    last = to if to is not None else frm
    if last[0] + 1 < dele.rows[0]:
        return frm, to                            # 도형 아래쪽만 지워졌다
    if mode == "absolute":
        return walk(1, dist(1, frm)), (walk(1, dist(1, to)) if to is not None else None)
    new_from = move(frm)
    if to is None:
        return new_from, None
    if mode == "twoCell":
        new_to = move(to)
        if frm[0] + 1 in dele and new_to == new_from:
            return None                           # 걸친 행이 모두 지워졌다 — Excel 도 도형을 지운다
        return new_from, new_to
    size = max(dist(frm[0] + 1, to) - frm[1], 0)
    return new_from, walk(frm[0] + 1, new_from[1] + size)


def _anchor_pos(el):
    if el is None:
        return None, None, None
    row = next((c for c in el if _local(c) == "row"), None)
    off = next((c for c in el if _local(c) == "rowOff"), None)
    return (int(row.text), int(off.text) if off is not None else 0), row, off


def _apply_anchor(anchor, mode, dele, heights):
    """from/to 를 가진 요소 하나. 돌려주는 값: None 통째로 지워짐 · True 바뀜 · False 그대로."""
    kids = {_local(c): c for c in anchor if isinstance(c.tag, str)}
    frm, f_row, f_off = _anchor_pos(kids.get("from"))
    to, t_row, t_off = _anchor_pos(kids.get("to"))
    if frm is None:
        return False
    new = _move_anchor(frm, to, mode, dele, heights, _EMU_PX)
    if new is None:
        return None
    changed = False
    for old, now, row, off in ((frm, new[0], f_row, f_off), (to, new[1], t_row, t_off)):
        if now is not None and now != old:
            row.text = str(now[0])
            if off is not None:
                off.text = str(now[1])
            changed = True
    return changed


def _shift_controls(root, dele, heights) -> dict:
    """시트 안 양식 컨트롤·OLE 개체의 자리(objectPr/controlPr 의 anchor). {shapeId: 지워졌나}."""
    out = {}
    for anchor in _outside(root, _q("anchor")):
        item = anchor.getparent().getparent() if anchor.getparent() is not None else None
        if item is None or _local(item) not in ("control", "oleObject"):
            continue
        on = [anchor.get(k) in ("1", "true") for k in ("moveWithCells", "sizeWithCells")]
        mode = "twoCell" if all(on) else ("oneCell" if on[0] else "absolute")
        gone = _apply_anchor(anchor, mode, dele, heights) is None
        out[item.get("shapeId")] = gone
        if gone:
            _remove_control(item)
    return out


def _remove_control(item) -> None:
    """컨트롤을 빼고, 비게 된 mc:Choice · mc:AlternateContent · controls 껍데기도 뺀다."""
    el = item
    while True:
        parent = el.getparent()
        if _local(el) == "Choice":                # Choice 만 빼면 Fallback 의 옛 컨트롤이 되살아난다
            el = parent
            parent = el.getparent()
        _remove(el)
        if _local(parent) not in ("controls", "oleObjects", "Choice") \
                or any(isinstance(c.tag, str) for c in parent):
            return
        el = parent


def _drawing_part(data: bytes, dele, heights):
    root = etree.fromstring(data)
    changed = False
    for el in list(root.iter()):
        name = _local(el)
        if name not in ("twoCellAnchor", "oneCellAnchor"):
            continue
        mode = (el.get("editAs") or "twoCell") if name == "twoCellAnchor" else "oneCell"
        hit = _apply_anchor(el, mode, dele, heights)
        if hit is None:
            top = el
            while _local(top.getparent()) in ("Choice", "AlternateContent"):
                top = top.getparent()
            _remove(top)
        changed |= hit is not False
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True) if changed else None


# ── 메모 ─────────────────────────────────────────────────────────────────────

def _comments_part(data: bytes, dele, item_name):
    """comments · threadedComments 의 ref. 지운 행의 메모는 뺀다(스레드는 답글까지 함께)."""
    root = etree.fromstring(data)
    changed = False
    for el in [e for e in root.iter() if _local(e) == item_name]:
        ref = el.get("ref")
        new = shift_sqref(ref, dele)
        if new == ref:
            continue
        changed = True
        if new:
            el.set("ref", new)
        else:
            _remove(el)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True) if changed else None


# 접두사는 파일마다 다르다 — Excel 은 v:/x:, openpyxl 은 ns0:/ns2: 로 쓴다.
_VML_SHAPE = re.compile(r"<([\w.-]+:)?shape\b(?:[^>]*[^/>])?>.*?</(?(1)\1)shape>", re.S)
_VML_TYPE = re.compile(r"<(?:[\w.-]+:)?ClientData\b[^>]*\bObjectType\s*=\s*[\"']([^\"']+)")
_VML_ROW = re.compile(r"(<(?:[\w.-]+:)?Row>\s*)(\d+)(\s*</)")
_VML_ANCHOR = re.compile(r"(<(?:[\w.-]+:)?Anchor>)([^<]*)(</)")
_VML_FLAG = r"<(?:[\w.-]+:)?%s\b[^>]*?(?:/>|>\s*(?:True|t)?\s*</)"


def _vml_part(data: bytes, dele, heights, controls):
    """옛 그림 부품(메모 상자 · 양식 컨트롤). XML 로 안 읽히는 파일도 있어(<br> 등) 글자로만 고친다."""
    text = data.decode("utf-8", "surrogateescape")

    def flag(shape, name):
        return re.search(_VML_FLAG % name, shape, re.I) is not None

    def one(m):
        shape = m.group(0)
        kind = _VML_TYPE.search(shape)
        am = _VML_ANCHOR.search(shape)
        if kind is None:
            return shape
        nums = [n.strip() for n in am.group(2).split(",")] if am else []
        if len(nums) != 8 or not all(re.fullmatch(r"-?\d+", n) for n in nums):
            nums = None
        if kind.group(1) == "Note":
            rm = _VML_ROW.search(shape)
            if rm is None:
                return shape
            row = int(rm.group(2)) + 1
            if row in dele:
                return ""
            new = dele.shift(row)
            if new == row:
                return shape
            if nums:                              # 메모 상자는 자기 칸을 따라간다
                step = min(row - new, int(nums[2]))
                nums[2], nums[6] = str(int(nums[2]) - step), str(int(nums[6]) - step)
        else:
            if not nums:
                return shape
            sid = re.search(r"_x0000_s(\d+)", shape)
            sid = sid.group(1) if sid else None
            # 표시가 있으면 '함께 하지 않는다' 는 뜻이다(이름과 반대 — Excel 이 쓴 파일로 확인).
            still, keep = flag(shape, "MoveWithCells"), flag(shape, "SizeWithCells")
            mode = "absolute" if still else ("oneCell" if keep else "twoCell")
            moved = _move_anchor((int(nums[2]), int(nums[3])), (int(nums[6]), int(nums[7])),
                                 mode, dele, heights, 1)
            if controls.get(sid, moved is None):
                return ""
            if moved is None:
                return shape
            nums[2], nums[3] = map(str, moved[0])
            nums[6], nums[7] = map(str, moved[1])
            rm = None
        if nums:
            body = am.group(2)
            lead = body[:len(body) - len(body.lstrip())]
            shape = shape[:am.start(2)] + lead + ", ".join(nums) + shape[am.end(2):]
        if rm is not None:
            shape = _VML_ROW.sub(lambda k: f"{k.group(1)}{new - 1}{k.group(3)}", shape, count=1)
        return shape

    out = _VML_SHAPE.sub(one, text)
    return None if out == text else out.encode("utf-8", "surrogateescape")


# ── 표 ───────────────────────────────────────────────────────────────────────

class TableEditError(ValueError):
    """표를 Excel 이 열 수 없는 모양으로 바꾸려 했다 — 쓰지 않고 이유를 알린다."""
    explained = True                 # 문구를 그대로 보인다(file_errors.explained)


_KEEP_ONE = "표에서 삭제할 행 중 하나 이상을 병합 준비에서 제외한 후 다시 저장하세요."


def _refuse(root, why):
    raise TableEditError(f"표 '{root.get('displayName') or root.get('name')}' {why}\n원본 파일은 변경되지 않았습니다.")


def read_tables(zin, sheet_path) -> list:
    """시트의 표들 → [(관계 id, 부품 경로, 루트 요소)]. 못 읽는 표는 빼고 로그에 남긴다(그대로 둔다)."""
    names = set(zin.namelist())
    out = []
    for rid, kind, part in _rels_of(zin, sheet_path, names)[1]:
        if kind != "table":
            continue
        try:
            root = etree.fromstring(zin.read(part))
            if _parse_area(root.get("ref") or "") is not None:
                out.append((rid, part, root))
        except Exception:
            log.warning("표를 읽지 못했습니다: %s", part, exc_info=True)
    return out


def _header_cells(root) -> list:
    """표의 머리글 칸 → [(좌표, 열 문자, tableColumn)]. 머리글 없는 표면 []."""
    c1, r1, _c2, _r2 = _parse_area(root.get("ref"))
    if not int(root.get("headerRowCount") or 1):
        return []
    first = column_index_from_string(c1)
    letters = ((get_column_letter(first + i), col) for i, col in enumerate(root.iter(_q("tableColumn"))))
    return [(f"{letter}{r1}", letter, col) for letter, col in letters]


def header_refs(tables) -> set:
    """표 머리글 칸의 좌표들 — 이 칸은 글자여야 한다(숫자 칸이면 Excel 이 파일을 열지 못한다)."""
    return {ref for _rid, _part, root in tables for ref, _letter, _col in _header_cells(root)}


def _total_cells(root) -> list:
    """표의 요약 행 칸 → [(좌표, 열 문자, tableColumn)]. 요약 행이 없는 표면 [](꺼 둔 요약 행의 속성은 그대로 둔다)."""
    if not int(root.get("totalsRowCount") or 0):
        return []
    c1, _r1, _c2, r2 = _parse_area(root.get("ref"))
    first = column_index_from_string(c1)
    letters = ((get_column_letter(first + i), col) for i, col in enumerate(root.iter(_q("tableColumn"))))
    return [(f"{letter}{r2}", letter, col) for letter, col in letters]


def total_refs(tables) -> set:
    """표 요약 행 칸의 좌표들 — 쓴 글자를 표의 속성과 맞춰야 한다(_sync_totals)."""
    return {ref for _rid, _part, root in tables for ref, _letter, _col in _total_cells(root)}


def _sync_totals(root, written, del_cols, dele) -> bool:
    """덮어쓴 요약 행 칸에 맞춰 표의 요약 속성을 고친다 → 바뀌었나.

    totalsRowLabel 이 칸 글자와 다르면 Excel 이 파일 복구를 요구한다. 쓴 칸은 같은 글자로 두고(요약 행의 값은 숫자도
    글자로 쓴다), 비운 칸은 속성을 지운다. 값으로 바뀐 칸에는 요약 함수와 수식도 남기지 않는다.
    written = {쓴 좌표: 글자, 비웠으면 "", 글자가 아니면 None}.
    """
    cells = _total_cells(root)
    if dele and cells and _parse_area(root.get("ref"))[3] in dele:
        return False                              # 요약 행이 지워진다 — _table_part 가 속성을 모두 지운다
    changed = False
    for ref, letter, col in cells:
        if ref not in written and letter not in del_cols:
            continue
        before = etree.tostring(col)
        for k in ("totalsRowLabel", "totalsRowFunction"):
            col.attrib.pop(k, None)
        for el in col.findall(_q("totalsRowFormula")):
            col.remove(el)
        text = None if letter in del_cols else written[ref]
        if text:
            col.set("totalsRowLabel", _xstring(text))
        changed |= etree.tostring(col) != before
    return changed


def _xstring(text) -> str:
    """속성에 적을 글자 — 줄바꿈 · 탭은 _x000a_ 꼴로(그대로 쓰면 읽을 때 빈칸이 된다). 글자 그대로의 '_x0041_' 은
    칸 글자처럼 _x005f_x0041_ 로 적는다."""
    return re.sub(r"_(?=x[0-9A-Fa-f]{4}[_\x00-\x1f])|[\x00-\x1f]", lambda m: f"_x{ord(m.group(0)):04x}_", text)


def _col_name(text) -> str:
    """파일에 적힌 글자(칸 글자 · tableColumn 의 name) → 보이는 글자(_x000a_ 는 줄바꿈)."""
    return re.sub(r"_x([0-9A-Fa-f]{4})_", lambda m: chr(int(m.group(1), 16)), text or "")


def _rename_headers(root, patches, del_cols, dele) -> dict:
    """덮어쓴 머리글 칸에 맞춰 표의 열 이름을 바꾼다 → {옛 이름: 새 이름}.

    칸 글자와 열 이름이 다르면 Excel 이 파일을 열지 못한다. 빈칸 · 겹치는 이름은 표가 될 수 없어 저장을
    막는다. 외부 데이터 표(queryTable)는 어긋나도 열리므로 막지 않는다.
    """
    cells = _header_cells(root)
    if dele and cells and _parse_area(root.get("ref"))[1] in dele:
        return {}
    todo = []
    for ref, letter, col in cells:
        if letter in del_cols or ref in patches:
            new = "" if letter in del_cols else (patches[ref] or "")
            if new != _col_name(col.get("name")):
                todo.append((ref, col, new))
    if not todo:
        return {}
    query = root.get("tableType") == "queryTable"
    after = {id(col): _col_name(col.get("name")) for _r, _l, col in cells}
    after.update((id(col), new[:255]) for _r, col, new in todo)      # Excel 의 열 이름은 255자까지다
    count = {}
    for name in after.values():
        count[name.casefold()] = count.get(name.casefold(), 0) + 1
    renamed = {}
    for ref, col, _new in todo:
        old, new = _col_name(col.get("name")), after[id(col)]
        why = ("빈 값으로 변경할 수 없습니다. Excel 표의 머리글은 비워 둘 수 없습니다." if not new else
               f"'{new}'(으)로 변경할 수 없습니다. 같은 표에 동일한 이름의 열이 있습니다."
               if count[new.casefold()] > 1 else None)
        if why and query:
            continue
        if why:
            _refuse(root, f"의 머리글 셀 {ref}('{old}')을(를) {why}\n"
                          "해당 셀을 병합 준비에서 제외한 후 다시 저장하세요.")
        col.set("name", _xstring(new))
        renamed[old] = new
    return renamed


def _grown(c1, c2, lo, hi, added) -> int:
    """붙인 새 행이 범위에 이어지면 범위의 새 마지막 행, 아니면 hi.

    첫 새 행이 범위의 마지막 행 바로 다음(또는 범위 끝의 빈 행)이고 그 범위의 열에 값이 있어야 한다. 옛 범위로
    두면 새 행이 표 밖이라 표 이름을 쓰는 수식(SUM(표1[값]) 등)이 새 행을 보지 못했다.
    """
    a, b = column_index_from_string(c1), column_index_from_string(c2)
    rows = [r for r, cols in added if any(a <= c <= b for c in cols)]
    return max(hi, rows[-1]) if rows and rows[0] == added[0][0] and lo <= rows[0] <= hi + 1 else hi


def grow_filter(root, added) -> int:
    """시트 자동 필터를 이어 붙인 새 행까지 늘린다 → 늘어난 행 수."""
    af = root.find(_q("autoFilter"))
    area = _parse_area(af.get("ref") or "") if af is not None and added else None
    if area is None or area[0] is None:
        return 0
    c1, lo, c2, hi = area
    end = _grown(c1, c2, lo + 1, hi, added)
    if end > hi:
        af.set("ref", _area_text((c1, lo, c2, end)))
    return end - hi


def merges_from(root, row) -> list:
    """row 행부터 아래에 걸친 병합 칸 범위들."""
    box = root.find(_q("mergeCells"))
    areas = [_parse_area(el.get("ref") or "") for el in (box if box is not None else ())
             if isinstance(el.tag, str)]
    return [a for a in areas if a and a[0] and a[3] >= row]


def _filled(sheet_xml, area, added) -> bool:
    """고친 시트의 area(열 문자, 첫 행, 열 문자, 끝 행)에 이번에 붙인 새 행 말고 내용이 있는 칸이 있나."""
    c1, lo, c2, hi = area
    a, b, new = column_index_from_string(c1), column_index_from_string(c2), {r for r, _cols in added}
    for _ev, cell in etree.iterparse(io.BytesIO(sheet_xml), tag=_q("c")):
        letters, row = _CELL.match(cell.get("r") or "A0").groups()
        if (len(cell) and lo <= int(row) <= hi and int(row) not in new
                and a <= column_index_from_string(letters) <= b):
            return True
        cell.clear()
    return False


def body_rows(tables) -> dict:
    """고치기 전 표마다 데이터의 첫 행 · 끝 행 {부품: (첫 행, 끝 행)}."""
    out = {}
    for _rid, part, root in tables:
        _c1, r1, _c2, r2 = _parse_area(root.get("ref"))
        out[part] = (r1 + int(root.get("headerRowCount") or 1), r2 - int(root.get("totalsRowCount") or 0))
    return out


def shift_table_formulas(zin, replaced, dropped, deleted, self_sheet, sheets, bodies) -> None:
    """표에 저장된 계산 열 · 요약 행의 수식을 행 삭제에 맞춘다(replaced 를 채운다).

    Excel 은 표에 행을 추가하거나 요약 행을 다시 켤 때 이 수식을 쓴다 — 두면 새 행만 다른 셀을 참조한다.
    계산 열의 상대 참조는 첫 데이터 행 기준으로 적혀 있어, 그 행이 지워지면 남은 첫 행으로 옮겨 적은 뒤 고친다.
    bodies = 고친 시트의 표들(body_rows). 다른 시트의 표는 이 시트를 이름으로 가리키는 참조만 고친다."""
    from . import xlsx_writer as xw
    dele = Deleted(deleted)
    for part in sorted(n for n in set(zin.namelist()) - set(dropped) if n.startswith("xl/tables/")):
        data = replaced[part] if part in replaced else zin.read(part)
        if b"ColumnFormula" not in data and b"RowFormula" not in data:
            continue
        try:
            root, changed = etree.fromstring(data), False
        except etree.XMLSyntaxError:
            log.warning("표를 읽지 못했습니다: %s", part, exc_info=True)
            continue
        for el in root.iter(_q("calculatedColumnFormula"), _q("totalsRowFormula")):
            old = text = el.text or ""
            if part in bodies and _local(el) == "calculatedColumnFormula":
                first, last = bodies[part]
                top = dele.up(first)
                if top > last:
                    continue                      # 옮겨 적을 데이터 행이 남지 않았다
                text = xw._translate(text, f"A{first}", f"A{top}") if top != first else text
            if text:
                text = xw._rewrite_formula_rows(text, dele.rows, self_sheet, part in bodies, sheets)
            if text and text != old:
                el.text, changed = text, True
        if changed:
            replaced[part] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _blocked(blocks, c1, lo, c2, hi) -> bool:
    """그 범위에 병합 칸이나 여러 칸 배열 수식이 있나 — 표에 들어가면 Excel 이 파일을 열지 못한다."""
    a, b = column_index_from_string(c1), column_index_from_string(c2)
    return any(r1 <= hi and lo <= r2 and column_index_from_string(m1) <= b and a <= column_index_from_string(m2)
               for m1, r1, m2, r2 in blocks)


def _table_part(root, dele, added=(), blocks=(), filled=lambda area: False):
    """표 하나를 행 삭제(dele, 없으면 None)와 붙인 새 행에 맞춘다 → (바뀌었나, 표를 풀어야 하나, 늘린 행 수).
    blocks 는 고친 시트의 병합 칸과 배열 수식 범위들이다(표에 담을 수 없다).
    filled 는 고친 시트의 그 범위에 남은 내용이 있는지 알려 준다(드문 경우에만 부른다).

    머리글 행만 지워지면 **머리글 없는 표**로 둔다(Excel 은 이 조작 자체를 막는다). 옛 범위를 남기면 첫 행
    글자가 열 이름과 달라 Excel 이 파일을 열지 못한다. 데이터가 하나도 안 남으면 표를 푼다(값은 그대로).
    머리글은 남고 데이터 행만 모두 지워지면 바로 아래 행을 표의 데이터 행으로 쓴다. 요약 행이 있으면 그 자리에
    요약 행이 올라와 있어 저장을 막는다(바로 아래가 다른 표면 edit_tables 의 겹침 검사가 막는다).
    늘린 행 수는 행을 당긴 범위보다 길어진 만큼이다 — 외부 데이터 표는 이름 정의도 같은 만큼 늘려야 열린다.
    """
    c1, r1, c2, r2 = _parse_area(root.get("ref"))
    head = int(root.get("headerRowCount") or 1)
    total = int(root.get("totalsRowCount") or 0)
    cut = bool(dele) and r2 >= dele.rows[0]
    lo, hi, new_head, new_total, end = r1, r2, head, total, r2
    if cut:
        new_total = total if total and r2 not in dele else 0
        new_head = 0 if head and r1 in dele else head
        body = dele.span(r1 + head, r2 - total)
        if body is None and not new_head:
            return False, True, 0
        lo, hi = dele.span(r1, r2)
        if head and not new_head and not filled((c1, lo, c2, hi)):
            return False, True, 0                 # 머리글도 값도 없는 빈 행만 남았다
        if body is None and new_total:
            _refuse(root, "의 데이터 행이 모두 삭제되어 저장할 수 없습니다.\n" + _KEEP_ONE)
        # 표에는 데이터 행이 하나는 있어야 한다(Excel 도 빈 행을 남긴다)
        end = hi if body is not None else lo + new_head + new_total
        if body is None and _blocked(blocks, c1, end, c2, end):
            _refuse(root, "의 데이터 행이 모두 삭제되어 저장할 수 없습니다.\n" + _KEEP_ONE)
    if added and not new_total:                   # 요약 행 아래에 붙은 행은 표가 아니다
        more = _grown(c1, c2, lo + new_head, end, added)
        if not _blocked(blocks, c1, added[0][0], c2, more):
            end = more
    if not cut and end == r2:
        return False, False, 0
    if new_head != head:
        root.set("headerRowCount", "0")
        for tag in ("autoFilter", "sortState"):   # 필터 단추는 머리글에 달린다
            el = root.find(_q(tag))
            if el is not None:
                _remove(el)
    if total and not new_total:                   # 요약 행이 지워졌다
        root.attrib.pop("totalsRowCount", None)
        root.set("totalsRowShown", "0")
        for col in root.iter(_q("tableColumn")):
            for k in ("totalsRowLabel", "totalsRowFunction", "totalsRowCellStyle", "totalsRowDxfId"):
                col.attrib.pop(k, None)
            for el in col.findall(_q("totalsRowFormula")):
                col.remove(el)
    root.set("ref", _area_text((c1, lo, c2, end)))
    af = root.find(_q("autoFilter"))
    old = _parse_area(af.get("ref") or "") if af is not None else None
    if old is not None:
        af.set("ref", _area_text((old[0], lo, old[2], max(lo, end - new_total))))
    if cut:
        if old is not None:
            _shift_sort(af, dele)
        _shift_sort(root, dele)
    return True, False, end - hi


def edit_tables(zin, tables, sheet_xml: bytes, deleted, added, blocks, patches, del_cols, totals=None):
    """고친 시트의 표들을 이번 저장(행 삭제 · 새 행 · 머리글 · 요약 행 덮어쓰기 · 열 비우기)에 맞춘다.
    blocks 는 표에 담을 수 없는 범위들(_table_part), totals 는 요약 행에 쓴 글자들이다(_sync_totals 의 written).

    → ({부품: 새 바이트}, 뺄 부품 집합, 고친 시트 XML 또는 None, 표 이름 바꿀 거리, 이름 정의 바꿀 거리).
    표 이름 바꿀 거리는 {표 이름: None(표가 없어짐) 또는 {옛 열 이름: 새 이름}} — rename_table_refs 가 쓴다.
    이름 정의 바꿀 거리는 {이름: 더 늘릴 행 수 또는 None(이름을 뺀다)} — 이 시트의 이름만 해당한다.
    """
    dele = Deleted(deleted) if deleted else None
    names = set(zin.namelist())
    replaced, dropped, dead, refs, defined, areas = {}, set(), set(), {}, {}, []
    for rid, part, root in tables:
        cols = _rename_headers(root, patches, del_cols, dele)
        summed = _sync_totals(root, totals or {}, del_cols, dele)
        labels = {n for n in (root.get("displayName"), root.get("name")) if n}
        try:
            changed, gone, grew = _table_part(root, dele, added, blocks,
                                              lambda area: _filled(sheet_xml, area, added))
        except TableEditError:
            raise
        except Exception:
            log.warning("표를 저장에 맞추지 못했습니다: %s", part, exc_info=True)
            changed, gone, grew = False, False, 0
        if not gone:
            c1, lo, c2, hi = _parse_area(root.get("ref"))
            box = (column_index_from_string(c1), lo, column_index_from_string(c2), hi)
            if any(box[0] <= o[2] and o[0] <= box[2] and lo <= o[3] and o[1] <= hi for o in areas):
                _refuse(root, "의 범위가 같은 시트의 다른 표와 겹쳐 저장할 수 없습니다.\n" + _KEEP_ONE)
            areas.append(box)
        if cols:
            refs.update((n, cols) for n in labels)
        if gone:
            dead.add(rid)
            refs.update((n, None) for n in labels)
        elif changed or cols or summed:
            replaced[part] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        if not gone and not grew:
            continue
        t_rels, kids = _rels_of(zin, part, names)
        queries = [p for _i, k, p in kids if k == "queryTable"]
        for q in queries:                         # 외부 데이터 표의 범위는 숨은 이름(ExternalData_1)에도 있다
            name = etree.fromstring(zin.read(q)).get("name")
            if name:
                defined[name] = None if gone else grew
        if gone:
            dropped |= {part, *queries} | ({t_rels} & names)
    if not dead:
        return replaced, dropped, None, refs, defined
    root = etree.fromstring(sheet_xml)
    box = root.find(_q("tableParts"))
    for el in list(box) if box is not None else ():
        if isinstance(el.tag, str) and el.get(f"{{{_REL}}}id") in dead:
            box.remove(el)
    _drop_if_empty(box, "tablePart")
    sheet_xml = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    return replaced, dropped, sheet_xml, refs, defined


def _bracket_end(text, i) -> int:
    """text[i] 의 '[' 와 짝이 맞는 ']' 다음 자리. 열 이름 속 [ ] ' 앞에는 ' 가 붙는다."""
    depth = 0
    while i < len(text):
        if text[i] == "'":
            i += 1
        elif text[i] == "[":
            depth += 1
        elif text[i] == "]":
            depth -= 1
            if not depth:
                return i + 1
        i += 1
    return len(text)


def _rename_spec(spec, cols) -> str:
    """표 참조의 꺾쇠 부분([값] · [[#This Row],[값]] · [[가]:[나]])에서 열 이름을 바꾼다. 수식 글자도 칸 글자처럼
    _xHHHH_ 꼴로 적힌다 — 그대로 두면 Excel 이 다른 이름으로 읽어 파일을 열지 못한다."""
    from . import xlsx_writer as xw

    def one(text):
        new = None if text.startswith("#") else cols.get(re.sub(r"'(.)", r"\1", _col_name(text)).casefold())
        return text if new is None else xw._xstring(re.sub(r"([\[\]#'])", r"'\1", new))
    inner = spec[1:-1]
    if not inner.lstrip().startswith("["):
        return f"[{one(inner)}]"
    return "[" + re.sub(r"\[((?:'.|[^\[\]'])*)\]", lambda m: f"[{one(m.group(1))}]", inner) + "]"


_3D_REST = re.compile(r":(?:'(?:[^']|'')+'|[\w.]+)!")


class TableRefs:
    """없어진 표 · 이름이 바뀐 열을 가리키는 표 참조(표1 · 표1[열])를 고친다. Excel 도 이렇게 고친다.

    없어진 표의 이름이 수식에 남으면 Excel 이 파일을 열지 못한다. refs 는 edit_tables 가 돌려준 것이다.
    sheets 는 통합문서의 시트 이름들 — 표와 이름이 같은 시트로 시작하는 3D 참조(Data:Data2!A1)를 가려낸다."""

    def __init__(self, refs, sheets=()):
        self._sheets = {s.casefold() for s in sheets or ()}
        self.refs = {name.casefold(): cols and {old.casefold(): new for old, new in cols.items()}
                     for name, cols in refs.items()}
        alt = "|".join(re.escape(n) for n in sorted(refs, key=len, reverse=True))
        self._name = re.compile(rf"(?:{alt})(?![\w.(\\])", re.I)
        self._bytes = re.compile(alt.encode("utf-8"), re.I)

    def fix(self, formula) -> str:
        out, i, n = [], 0, len(formula or "")
        while i < n:
            ch, j = formula[i], i + 1
            if ch in "\"'":                       # 글자 · 따옴표로 감싼 시트 이름 — 통째로 넘긴다
                while True:
                    j = formula.find(ch, j) + 1 or n + 1
                    if formula[j:j + 1] != ch:
                        break
                    j += 1
            elif ch == "[":                       # 다른 표의 열 이름 · 외부 통합문서 번호
                j = _bracket_end(formula, i)
            elif i == 0 or not (formula[i - 1].isalnum() or formula[i - 1] in "_.!\\"):
                m = self._name.match(formula, i)
                if m:
                    end = _bracket_end(formula, m.end()) if formula[m.end():m.end() + 1] == "[" else m.end()
                    # '표이름!' 은 시트 참조다 — 실데이터에는 표와 시트의 이름이 같은 파일이 많다.
                    sheet = m.group(0).casefold() in self._sheets and _3D_REST.match(formula, end)
                    if not sheet and not formula[end:].lstrip().startswith("!"):
                        cols = self.refs[m.group(0).casefold()]
                        out.append("#REF!" if cols is None else
                                   m.group(0) + (_rename_spec(formula[m.end():end], cols) if end > m.end() else ""))
                        i = end
                        continue
            out.append(formula[i:j])
            i = j
        return "".join(out)

    def part(self, data: bytes, on_change=None):
        """시트 · 표 부품의 수식들을 고친 새 바이트. 바뀐 것이 없으면 None."""
        if not self._bytes.search(data):
            return None
        root = etree.fromstring(data)
        changed = False
        for el in root.iter(_q("f"), _q("calculatedColumnFormula"), _q("totalsRowFormula")):
            new = self.fix(el.text) if el.text else el.text
            if new != el.text:
                if on_change is not None:
                    on_change(el, el.text, new)
                el.text = new
                changed = True
        return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True) if changed else None


# ── 옮기지 못하는 범위 ───────────────────────────────────────────────────────

_RANGE_TEXT = re.compile(rb"<(?:[\w.-]+:)?(f|sqref)(?:\s[^<>]*)?>([^<]+)</")
_SPARK_GROUP = re.compile(rb"<((?:[\w.-]+:)?)sparklineGroup[\s>].*?</\1sparklineGroup\s*>", re.S)
_SPARK = re.compile(rb"<((?:[\w.-]+:)?)sparkline[\s>].*?</\1sparkline\s*>", re.S)


def _moves(data: bytes, deleted, self_sheet, sheets, own: bool = False) -> bool:
    """조각 안의 범위(c:f · xm:f …) 가운데 self_sheet 의 행 삭제로 달라져야 하는 것이 있나.
    own=True 면 그 시트 안의 조각이라 시트 이름 없는 범위도 그 시트의 것이다."""
    from . import xlsx_writer as xw
    for tag, raw in _RANGE_TEXT.findall(data):
        text = html.unescape(raw.decode("utf-8", "replace"))
        if tag == b"f" and xw._rewrite_formula_rows(text, deleted, self_sheet, own, sheets) != text:
            return True
    return False


def unmoved_sparklines(data: bytes, part, deleted, self_sheet, sheets, own: bool) -> set:
    """시트 하나의 스파크라인 중 행 삭제에 맞춰 옮겨지지 않는 것 {("sparkline", 부품, 자리)}.
    own=True 면 행을 지운 그 시트라 스파크라인이 놓인 칸도 본다."""
    out, dele = set(), Deleted(deleted)
    for group in _SPARK_GROUP.finditer(data, max(data.find(b"sparklineGroups"), 0)):
        items = list(_SPARK.finditer(group.group(0)))
        head = group.group(0)[:items[0].start()] if items else b""
        axis = _moves(head, deleted, self_sheet, sheets, own)          # 날짜 축의 범위
        for m in items:
            at = next((raw.decode("utf-8", "replace") for tag, raw in _RANGE_TEXT.findall(m.group(0))
                       if tag == b"sqref"), "")
            if axis or _moves(m.group(0), deleted, self_sheet, sheets, own) \
                    or (own and shift_sqref(at, dele) != " ".join(at.split())):
                out.add(("sparkline", part, at))
    return out


def unmoved_ranges(zin, replaced, dropped, deleted, self_sheet, sheets) -> set:
    """행 삭제에 맞춰 범위가 옮겨지지 않는 차트와 피벗 테이블 원본 {("chart" | "pivot", 부품)}.

    차트는 어느 시트(차트 시트 포함)에 있든 본다. 이름이나 표를 원본으로 쓰는 것은 그 이름 · 표가 함께
    옮겨지므로 넣지 않는다. 이번 삭제로 도형째 없어지는 차트도 뺀다."""
    names, dele, out = set(zin.namelist()), Deleted(deleted), set()
    for rels in sorted(n for n in names if n.endswith(".rels")):
        folder, _s, base = rels.rpartition("_rels/")
        owner = folder + base[:-5]
        if owner not in names or owner in dropped:
            continue
        for rid, kind, part in _rels_of(zin, owner, names)[1]:
            if part in dropped:
                continue
            try:
                if kind in ("chart", "chartEx"):
                    if owner in replaced and f'"{rid}"'.encode() not in replaced[owner]:
                        continue
                    hit = _moves(zin.read(part), deleted, self_sheet, sheets)
                elif kind == "pivotCacheDefinition":
                    hit = _pivot_source_moves(zin.read(part), dele, self_sheet)
                else:
                    continue
            except Exception:
                log.warning("참조 범위를 읽지 못했습니다: %s", part, exc_info=True)
                continue
            if hit:
                out.add(("chart" if kind != "pivotCacheDefinition" else "pivot", part))
    return out


def _pivot_source_moves(data: bytes, dele, self_sheet) -> bool:
    """피벗 캐시의 원본이 이 시트의 범위이고 행 삭제로 달라져야 하나. 원본은 맨 앞에 있어 거기까지만 읽는다."""
    for _ev, el in etree.iterparse(io.BytesIO(data), events=("end",)):
        name = _local(el)
        if name in ("worksheetSource", "rangeSet"):
            ref = el.get("ref")
            if (ref and not el.get("name") and el.get(f"{{{_REL}}}id") is None
                    and (el.get("sheet") or "").casefold() == self_sheet.casefold()
                    and shift_sqref(ref, dele) != ref):
                return True
        elif name == "cacheSource":
            break
    return False


# ── 시트에 딸린 부품 전부 ────────────────────────────────────────────────────

def _rels_of(zin, part, names):
    from . import xlsx_writer as xw
    rp = f"{posixpath.dirname(part)}/_rels/{posixpath.basename(part)}.rels"
    if rp not in names:
        return rp, []
    out = []
    for rel in xw._child_elements(etree.fromstring(zin.read(rp))):
        target = xw._rel_target_part(rp, rel)
        if target in names:
            out.append((rel.get("Id"), (rel.get("Type") or "").rsplit("/", 1)[-1], target))
    return rp, out


def shift_related(zin, sheet_path, deleted, heights, controls) -> dict:
    """고친 시트에 딸린 부품(메모·그림)을 행 삭제에 맞춘다 → {부품: 새 바이트}. 표는 edit_tables.

    한 부품이 뜻밖의 모양이면 그 부품만 그대로 두고 로그에 남긴다 — 값 저장까지 막을 일은 아니다.
    """
    dele = Deleted(deleted)
    replaced = {}
    for _rid, kind, part in _rels_of(zin, sheet_path, set(zin.namelist()))[1]:
        new = None
        try:
            if kind == "comments":
                new = _comments_part(zin.read(part), dele, "comment")
            elif kind == "threadedComment":
                new = _comments_part(zin.read(part), dele, "threadedComment")
            elif kind == "vmlDrawing":
                new = _vml_part(zin.read(part), dele, heights, controls)
            elif kind == "drawing":
                new = _drawing_part(zin.read(part), dele, heights)
        except Exception:
            log.warning("행 삭제에 맞춰 옮기지 못했습니다: %s", part, exc_info=True)
            continue
        if new is not None:
            replaced[part] = new
    return replaced
