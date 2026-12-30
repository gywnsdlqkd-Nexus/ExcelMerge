"""자체 점검 — 빌드된 exe 를 **화면 없이** 몰아 본다(릴리스 게이트용).

    ExcelMerge.exe --selfcheck <A 파일> <B 파일> <결과.json>

실제 키보드·마우스를 쓰던 uicheck.py 는 화면 좌표와 색을 짐작해야 했고, 그 짐작이
일곱 번 틀렸다(DPI · 포그라운드 · 최대화 · 경로칸 · 메뉴 위치 · 첫 실행 지연 · 색 가정).
게다가 도는 동안 사용자의 마우스를 가져갔다. 이 모드는 그 둘을 다 없앤다.

  · Qt 를 offscreen 으로 띄운다 — 창도, 작업 표시줄도, 입력 장치도 쓰지 않는다.
  · 입력은 Qt 안에서 만든다(QTest). 단축키 우선순위(ShortcutOverride)까지 실제 키와
    같은 경로를 탄다 — v219(셀값란 Ctrl+C 를 표가 가로챔)가 바로 그 경로의 버그였다.
  · 판단은 화면이 아니라 **앱 상태**로 한다: 상태바 · 클립보드 · 병합 준비 · 파일 · 예외.
  · 클립보드도 offscreen 플랫폼의 프로세스 안 것이라 사용자 클립보드를 건드리지 않는다.
  · 설정·로그도 임시 폴더로 돌린다(isolate_environment) — 사용자 것을 더럽히지 않는다.

못 잡는 것: OS 입력 · 창 활성화 · DPI 처럼 Qt 바깥의 문제. 그건 손으로 돌리는
uicheck.py 의 몫으로 남긴다.

이 모듈은 **excelmerge 의 다른 모듈을 import 하지 않는다**(맨 위에서). 진단 로그는
import 순간 %APPDATA% 아래로 경로가 정해지므로, 격리가 그보다 먼저 일어나야 한다.
"""
import hashlib
import json
import os
import shutil
import stat
import sys
import tempfile
import time
import traceback
from contextlib import contextmanager

FLAG = "--selfcheck"


def requested(argv=None) -> bool:
    return FLAG in (sys.argv if argv is None else argv)[1:]


def isolate_environment():
    """excelmerge 를 import 하기 **전에** 부른다.

    APPDATA 를 임시 폴더로 — 설정(prefs.json)·진단 로그·크래시 로그가 사용자 것과 섞이지
    않는다. 임시 경로의 비교 기록이 사용자 설정에 쌓이던 것도 막는다(uicheck 는 쌓았다).
    """
    os.environ["APPDATA"] = tempfile.mkdtemp(prefix="excelmerge_selfcheck_")
    os.environ["QT_QPA_PLATFORM"] = "offscreen"


# ── 작은 도구 ───────────────────────────────────────────────────────────────

def _pump(seconds=0.05):
    from PyQt5.QtWidgets import QApplication
    app = QApplication.instance()
    end = time.time() + seconds
    while True:
        app.processEvents()
        if time.time() >= end:
            return
        time.sleep(0.01)


def _wait(pred, timeout):
    """pred() 가 참이 될 때까지 이벤트를 돌린다 → 참이 됐는지."""
    end = time.time() + timeout
    while time.time() < end:
        _pump(0.02)
        if pred():
            return True
    return bool(pred())


def _sha(path):
    with open(path, "rb") as f:
        return hashlib.sha256(f.read()).hexdigest()


def _writable_copy(src, dst):
    shutil.copy2(src, dst)
    os.chmod(dst, stat.S_IWRITE | stat.S_IREAD)    # P4V 읽기 전용 속성이 따라온다
    return dst


def _press(widget, key, modifier=None):
    """키 한 번. 수정자 키는 반드시 뗀다 — 눌린 채 남으면 다음 입력이 Ctrl+… 가 된다."""
    from PyQt5.QtCore import Qt
    from PyQt5.QtTest import QTest
    mod = Qt.NoModifier if modifier is None else modifier
    QTest.keyClick(widget, key, mod)
    if modifier == Qt.ControlModifier:
        QTest.keyRelease(widget, Qt.Key_Control, Qt.NoModifier)
    elif modifier == Qt.AltModifier:
        QTest.keyRelease(widget, Qt.Key_Alt, Qt.NoModifier)
    _pump()


# 비교 파일에 따라 정상적으로 뜨는 질문(제목) — 읽고 넘길 안내라 '예' 로 답한다. 나머지는 '아니요'.
_ACCEPTED_QUESTIONS = ("계산 결과가 없는 수식", "포함되지 않는 변경 내용")


@contextmanager
def _recorded_dialogs(seen):
    """알림 창을 띄우는 대신 (종류, 제목, 본문)으로 받아 둔다.

    offscreen 에서도 모달 창은 exec 루프에서 멈춘다 — 누를 사람이 없다. 띄웠다는
    사실과 내용이 곧 검사 대상이다(v221 의 증상이 '오류 창이 뜬다' 였다).
    """
    from PyQt5.QtWidgets import QMessageBox
    saved = {k: QMessageBox.__dict__[k] for k in ("information", "warning", "critical", "question")}

    def rec(kind, answer):
        def f(parent, title, text, *a, **k):
            seen.append((kind, str(title), str(text)))
            return QMessageBox.Yes if kind == "question" and title in _ACCEPTED_QUESTIONS else answer
        return staticmethod(f)

    QMessageBox.information = rec("information", QMessageBox.Ok)
    QMessageBox.warning = rec("warning", QMessageBox.Ok)
    QMessageBox.critical = rec("critical", QMessageBox.Ok)
    # _ACCEPTED_QUESTIONS 밖의 질문은 이 점검의 흐름에 없다. 뜨면 '아니요' — 묻는 일을 대신 승낙하지 않는다.
    QMessageBox.question = rec("question", QMessageBox.No)
    try:
        yield
    finally:
        for k, v in saved.items():
            setattr(QMessageBox, k, v)


@contextmanager
def _recorded_exceptions(errors):
    """Qt 슬롯에서 새어 나온 예외를 받아 둔다. 앱은 죽지 않지만 사용자는 오류 창을 본다."""
    prev = sys.excepthook

    def hook(exc_type, exc, tb):
        errors.append("".join(traceback.format_exception(exc_type, exc, tb)))

    sys.excepthook = hook
    try:
        yield
    finally:
        sys.excepthook = prev


# ── 네이티브 집계(저장별) ──────────────────────────────────────────────────────
# 설계 메모 v4 7.5: 결과 JSON 은 확인한 저장 하나하나에 귀속되는 네이티브 횟수(scope ID, 작업,
# 기대 횟수, attempts, completions)를 담는다. 기대 횟수는 픽스처에서 계산한다 — 2파일 저장은
# 승격 1번, 순서·수식 검사는 저장한 파일의 워크시트 수만큼. 3파일 저장은 결정이 있는 시트마다
# 승격 1번과 쓰기 1번(쓰기마다 워크시트 수만큼 검사). 바뀐 시트마다 값이 바뀌는 픽스처를 쓴다.

_NATIVE_SAVES = []


def _worksheet_count(path):
    import zipfile
    with zipfile.ZipFile(path) as z:
        return sum(1 for n in z.namelist() if n.startswith("xl/worksheets/") and n.endswith(".xml"))


def _save_scopes():
    """저장 집계 단위만 — 읽기 판정의 단위("read:" 로 시작, 읽기 설계 v2 8.2)는 뺀다."""
    from excelmerge import native
    return [s for s in native.recent_scopes() if not str(s.get("label", "")).startswith("read:")]


def _scopes_now():
    """지금까지 만든 마지막 scope ID — 저장 뒤 이보다 큰 ID 의 저장 집계만 그 저장의 것이다.
    (최근 목록은 64개짜리 고리라 순번으로 자르면 밀려난 항목을 놓칠 수 있다.)"""
    from excelmerge import native
    return native.Scope("selfcheck:marker", mode_value="off").scope_id


def _note_native_save(kind, n0, expected):
    """저장 하나(kind)가 쓴 네이티브 집계 단위를 기록한다 — n0 는 저장 전에 _scopes_now() 가 준 scope ID."""
    from excelmerge import native
    scopes = [s for s in _save_scopes() if s["scope_id"] > n0]
    _NATIVE_SAVES.append({
        "save": kind, "mode": native.mode(), "expected": expected,
        "scopes": [{"scope_id": s["scope_id"], "label": s["label"], "mode": s["mode"],
                    "counters": s["counters"]} for s in scopes]})


def _expected_style_reads(patches, inserts, style_src):
    """저장 전 계획에서 서식 좌표가 남을 원본 수를 센다. 네이티브 집계는 참조하지 않는다."""
    refs = [src for target, src in style_src.items() if target in patches]
    refs.extend(src for cells in inserts.values() for _, _, src in cells if src is not None)
    # 두 파일은 단일 원본 좌표, 세 파일은 (원본 태그, 좌표)다.
    return len({ref[0] if isinstance(ref, tuple) else None for ref in refs})


def _native_save_checks(ok):
    """off: 네이티브 호출 0(되돌리기 스위치). 1 · strict: 저장마다 집계 단위 하나, 작업마다
    attempts = completions = 기대 횟수, 거절·오류·건너뜀 0. 서식은 0회도 가능하다.
    auto 는 기록만 한다."""
    for rec in _NATIVE_SAVES:
        m, scopes, name = rec["mode"], rec["scopes"], rec["save"]
        if m == "auto":
            continue
        if m == "off":
            calls = sum(c["attempts"] for s in scopes for c in s["counters"].values())
            ok("네이티브 꺼짐 — 호출 0(%s)" % name, len(scopes) == 1 and calls == 0,
               "scopes=%d attempts=%d" % (len(scopes), calls))
            continue
        bad = []
        if len(scopes) != 1:
            bad.append("scopes=%d" % len(scopes))
        else:
            cs = scopes[0]["counters"]
            for op, want in rec["expected"].items():
                c = cs.get(op) or {}
                if op == "cell_styles" and want == 0 and op not in cs:
                    continue
                valid = want > 0 or (op == "cell_styles" and want == 0)
                if not (valid and c.get("attempts") == want and c.get("completions") == want):
                    bad.append("%s %s/%s != %d" % (op, c.get("completions"), c.get("attempts"), want))
                extra = {k: c.get(k) for k in ("refused", "error", "bypass", "unavailable", "stale",
                                                "incompatible") if c.get(k)}
                if extra:
                    bad.append("%s %s" % (op, extra))
        ok("네이티브 집계 = 기대 횟수(%s)" % name, not bad,
           "; ".join(bad) or json.dumps(rec["expected"], ensure_ascii=False))


# ── 읽기 점검(읽기 설계 v2 12.6) ───────────────────────────────────────────────
# 저장 점검 뒤에 돈다. 직접 만든 작은 통합 문서 3개(e1 · e2 = 값이 같고 바이트가 다름 · d = 둘째 시트만
# 다름)로 공개 경로를 부르고, 출력은 고정값과 비교한다. 모드 1 · strict 는 작업마다
# attempts = completions = 기대 횟수 > 0(거절 · 오류 · 건너뜀 0), 모드 0 은 네이티브 시도 0, auto 는 기록만.
# 집계 단위 이름은 "read:selfcheck-…"(SheetDiffWorker 는 자기 단위 "read:sheet-diff" 를 쓴다) —
# 저장 집계(_save_scopes)는 "read:" 단위를 빼므로 저장 점검과 섞이지 않는다.

_NATIVE_READS = []

_READ_E = {"Data": [["ID", "Num", "Flag"], ["k1", 1.5, True], ["k2", 3, False]],
           "More": [["m1", "alpha"], ["m2", "beta"]]}
_READ_LOAD_EXPECTED = [["ID", "Num", "Flag"], ["k1", "1.5", "true"], ["k2", "3", "false"]]


def _col_letter(i):
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def _xlsx(path, sheets, shared=False, num_suffix=""):
    """최소 xlsx(표준 라이브러리 zipfile). 수식 셀은 (수식, 결과)다. shared=True 면 문자열을 공유 문자열 표로,
    num_suffix(예: ".0")는 정수 숫자 칸의 표기만 바꾼다 — 값은 같고 바이트만 다른 파일을 만든다."""
    import zipfile
    from xml.sax.saxutils import escape
    sst = []
    parts = {}
    for i, (name, rows) in enumerate(sheets.items(), 1):
        cells_xml = []
        for r, row in enumerate(rows, 1):
            cs = []
            for c, v in enumerate(row):
                ref = "%s%d" % (_col_letter(c), r)
                if isinstance(v, tuple):
                    cs.append('<c r="%s"><f>%s</f><v>%s</v></c>' % (ref, escape(v[0]), v[1]))
                elif isinstance(v, bool):
                    cs.append('<c r="%s" t="b"><v>%d</v></c>' % (ref, int(v)))
                elif isinstance(v, (int, float)):
                    txt = repr(v) if isinstance(v, float) else "%d%s" % (v, num_suffix)
                    cs.append('<c r="%s"><v>%s</v></c>' % (ref, txt))
                elif shared:
                    if v not in sst:
                        sst.append(v)
                    cs.append('<c r="%s" t="s"><v>%d</v></c>' % (ref, sst.index(v)))
                else:
                    cs.append('<c r="%s" t="inlineStr"><is><t>%s</t></is></c>' % (ref, escape(v)))
            cells_xml.append('<row r="%d">%s</row>' % (r, "".join(cs)))
        parts["xl/worksheets/sheet%d.xml" % i] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<sheetData>%s</sheetData></worksheet>' % "".join(cells_xml))
    n = len(sheets)
    ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    rns = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
    parts["xl/workbook.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook %s %s><sheets>%s</sheets></workbook>'
        % (ns, rns, "".join('<sheet name="%s" sheetId="%d" r:id="rId%d"/>' % (escape(nm), i, i)
                            for i, nm in enumerate(sheets, 1))))
    rels = ['<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
            'relationships/worksheet" Target="worksheets/sheet%d.xml"/>' % (i, i) for i in range(1, n + 1)]
    over = ['<Override PartName="/xl/worksheets/sheet%d.xml" ContentType="application/'
            'vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' % i for i in range(1, n + 1)]
    if shared:
        parts["xl/sharedStrings.xml"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst %s count="%d" uniqueCount="%d">%s</sst>'
            % (ns, len(sst), len(sst), "".join("<si><t>%s</t></si>" % escape(s) for s in sst)))
        rels.append('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                    'relationships/sharedStrings" Target="sharedStrings.xml"/>' % (n + 1))
        over.append('<Override PartName="/xl/sharedStrings.xml" ContentType="application/'
                    'vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>')
    parts["xl/_rels/workbook.xml.rels"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.'
        'openxmlformats.org/package/2006/relationships">%s</Relationships>' % "".join(rels))
    parts["_rels/.rels"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.'
        'openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.'
        'openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>')
    parts["[Content_Types].xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.'
        'org/package/2006/content-types"><Default Extension="rels" ContentType="application/'
        'vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/'
        'vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>%s</Types>' % "".join(over))
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name in ("[Content_Types].xml", "_rels/.rels", "xl/workbook.xml", "xl/_rels/workbook.xml.rels"):
            z.writestr(name, parts.pop(name))
        for name in sorted(parts):
            z.writestr(name, parts[name])
    return path


def _read_fixture(workdir):
    d = os.path.join(workdir, "read_fixture")
    os.makedirs(d, exist_ok=True)
    changed = {"Data": _READ_E["Data"], "More": [["m1", "alpha"], ["m2", "BETA"]]}
    return (_xlsx(os.path.join(d, "e1.xlsx"), _READ_E),
            _xlsx(os.path.join(d, "e2.xlsx"), _READ_E, shared=True, num_suffix=".0"),
            _xlsx(os.path.join(d, "d.xlsx"), changed))


def _note_native_read(check, scope, expected):
    _NATIVE_READS.append({"check": check, "scope_id": scope["scope_id"], "label": scope["label"],
                          "mode": scope["mode"], "expected": expected, "counters": scope["counters"]})


def _finished(scope):
    scope.finish()
    return {"scope_id": scope.scope_id, "label": scope.label, "mode": scope.mode,
            "counters": scope.counters()}


def _read_checks(ok, workdir):
    """읽기 경로 점검(읽기 설계 v2 12.6). 출력은 모든 모드에서 고정값과 같아야 한다."""
    from excelmerge import folder_compare, loaders, native
    from excelmerge.workers import SheetDiffWorker
    _NATIVE_READS.clear()
    e1, e2, d = _read_fixture(workdir)

    def clear():
        loaders.clear_values_cache()
        loaders._sheet_names_cache.clear()
        folder_compare._pair_equal_cache.clear()

    try:
        for check, other, want in (("같은 값 쌍", e2, True), ("다른 값 쌍", d, False)):
            clear()
            s = native.Scope("read:selfcheck-equal")
            got = folder_compare.content_equal(e1, other, native_scope=s)
            ok("읽기: content_equal %s = %s" % (check, want), got is want, repr(got))
            _note_native_read("content_equal " + check, _finished(s), {"read_open": 1, "sheet_equal": 2})

        clear()
        n0 = _scopes_now()
        w = SheetDiffWorker(e1, d, ["Data", "More"])
        out = {}
        w.done.connect(lambda v: out.__setitem__("changed", sorted(v)))
        w.error.connect(lambda e: out.__setitem__("error", e))
        w.run()
        ok("읽기: 시트 탭 판정 = ['More']", out.get("changed") == ["More"] and "error" not in out, repr(out))
        mine = [x for x in native.recent_scopes() if x["scope_id"] > n0 and x["label"] == "read:sheet-diff"]
        if len(mine) == 1:
            _note_native_read("SheetDiffWorker", mine[0], {"read_open": 1, "sheet_equal": 2})
        else:
            ok("읽기: 시트 탭 판정 집계 단위 하나", False, "scopes=%d" % len(mine))

        clear()
        s = native.Scope("read:selfcheck-load")
        got = loaders.load_values_any(e1, None, "Data", native_scope=s)
        ok("읽기: 값 읽기(캐시 없음) = 고정값", got == _READ_LOAD_EXPECTED, repr(got)[:200])
        _note_native_read("load_values_any", _finished(s), {"load_values": 1})
    except Exception:
        ok("읽기 점검 자체가 실패", False, traceback.format_exc()[-800:])
    finally:
        clear()
    _native_read_checks(ok)


def _native_read_checks(ok):
    """off: 네이티브 시도 0. 1 · strict: 작업마다 attempts = completions = 기대 횟수 > 0,
    거절 · 오류 · 건너뜀 0, 기대에 없는 작업 시도 0. auto 는 기록만 한다."""
    for rec in _NATIVE_READS:
        m, cs, name = rec["mode"], rec["counters"], rec["check"]
        if m == "auto":
            continue
        if m == "off":
            calls = sum(c["attempts"] for c in cs.values())
            ok("읽기 네이티브 꺼짐 — 호출 0(%s)" % name, calls == 0, "attempts=%d" % calls)
            continue
        bad = []
        for op, want in rec["expected"].items():
            c = cs.get(op) or {}
            if not (want > 0 and c.get("attempts") == want and c.get("completions") == want):
                bad.append("%s %s/%s != %d" % (op, c.get("completions"), c.get("attempts"), want))
        for op, c in cs.items():
            extra = {k: c.get(k) for k in ("refused", "error", "bypass", "unavailable", "stale",
                                            "incompatible") if c.get(k)}
            if extra:
                bad.append("%s %s" % (op, extra))
            if op not in rec["expected"] and c.get("attempts"):
                bad.append("%s 뜻밖의 시도 %d" % (op, c["attempts"]))
        ok("읽기 네이티브 집계 = 기대 횟수(%s)" % name, not bad,
           "; ".join(bad) or json.dumps(rec["expected"], ensure_ascii=False))


# ── 점검 ────────────────────────────────────────────────────────────────────

def run_checks(a_src, b_src, workdir, timeout=90.0):
    """A/B 를 workdir 에 복사해 열고 사용자 흐름을 몰아 본다 → [{name, ok, detail}].

    원본은 읽기만 한다. QApplication 은 호출하는 쪽이 만들어 둔다.
    """
    from PyQt5.QtWidgets import QApplication

    from excelmerge.main_window import MainWindow

    checks = []
    _NATIVE_SAVES.clear()

    def ok(name, cond, detail=""):
        checks.append({"name": name, "ok": bool(cond), "detail": str(detail)})
        return bool(cond)

    ext_a, ext_b = os.path.splitext(a_src)[1], os.path.splitext(b_src)[1]
    a = _writable_copy(a_src, os.path.join(workdir, "A" + ext_a))
    b = _writable_copy(b_src, os.path.join(workdir, "B" + ext_b))
    sha_a0, sha_b0 = _sha(a), _sha(b)

    dialogs, errors, status = [], [], []
    with _recorded_dialogs(dialogs), _recorded_exceptions(errors):
        win = MainWindow()
        win.show()
        QApplication.setActiveWindow(win)
        try:
            _drive(win, a, b, sha_a0, sha_b0, dialogs, errors, status, ok, timeout)
            _drive3(win, a_src, b_src, workdir, dialogs, ok, timeout)
            _drive_value_notes(win, workdir, ok, timeout)
        finally:
            win.close()
            win.deleteLater()
            _pump(0.3)
    _native_save_checks(ok)
    _read_checks(ok, workdir)
    ok("처리되지 않은 예외 없음", not errors,
       errors[0].strip().splitlines()[-1] if errors else "")
    return checks


def _drive(win, a, b, sha_a0, sha_b0, dialogs, errors, status, ok, timeout):
    from PyQt5.QtCore import QPoint, Qt
    from PyQt5.QtWidgets import QApplication, QMenu

    from excelmerge.constants import DIR_A2B

    view = win.open_file_compare(a, b)
    view.status.messageChanged.connect(status.append)

    def compared():
        return any(m.startswith("비교 완료") for m in status + [view.status.currentMessage()])

    if not ok("비교 완료", _wait(compared, timeout),
              status[-1] if status else "상태바에 아무것도 안 떴다"):
        return

    table = view.panel_a.table
    box = view.panel_a.cell_edit

    # 1) 셀값란 Ctrl+C — 셀값란의 글자가 복사돼야 한다(v219: 표가 가로채 경로·표가 복사됨)
    spot = _land_on_a_value(view, table)                 # A 쪽 값이 있는 변경 셀로 Alt+Down
    value = box.toPlainText()
    if ok("셀값란에 값이 뜸", value.strip(),
          value[:40] if value.strip() else
          ("A 쪽에 값이 있는 칸이 없다" if spot is None else
           f"목표 {spot} · 현재 {table._current_cell()} — 셀값란이 비었다")):
        cb = QApplication.clipboard()
        cb.setText("<SELFCHECK>")
        box.setFocus()
        box.selectAll()
        _pump()
        _press(box, Qt.Key_C, Qt.ControlModifier)
        got = cb.text()
        ok("셀값란 Ctrl+C 가 그 값을 복사", got == value, repr(got[:40]))

    # 2) 우클릭 메뉴 → A → B 병합 준비 (메뉴는 실제로 띄우고 그 항목을 고른다)
    table.setFocus()
    _press(table, Qt.Key_A, Qt.ControlModifier)          # 전체 선택
    table._popup_cell_menu(table.viewport().mapToGlobal(QPoint(5, 5)))
    _pump(0.2)
    menu = QApplication.activePopupWidget()
    if not ok("우클릭 메뉴가 뜸", isinstance(menu, QMenu)):
        return
    items = [act for act in menu.actions() if not act.isSeparator()]
    ok("첫 항목이 A → B 병합 준비", items and items[0].text().startswith("A → B"),
       [act.text() for act in items])
    pick = next((act for act in items if act.text().startswith("A → B")), None)
    menu.close()
    if pick is None:
        return
    pick.trigger()
    _pump(0.2)
    staged = dict(view._staged)
    if not ok("병합 준비됨 (A → B)", staged and all(v == DIR_A2B for v in staged.values()),
              f"{len(staged)}칸"):
        return

    # 3) Ctrl+S — B 만 바뀌어야 한다
    from excelmerge.merge_build import build_side_patches
    styles = _expected_style_reads(*build_side_patches(
        DIR_A2B, view._diff_matrix, view._diff_row_meta, staged, view._diff_col_meta))
    n0 = len(dialogs)
    s0, sheets_b = _scopes_now(), _worksheet_count(b)
    _press(table, Qt.Key_S, Qt.ControlModifier)
    _wait(lambda: any(d[1] in ("저장 완료", "오류") for d in dialogs[n0:]), timeout)
    _note_native_save("2파일 저장", s0, {"promote": 1, "order_scan": sheets_b,
                                         "formula_scan": sheets_b, "cell_styles": styles})
    after = dialogs[n0:]
    ok("저장 완료 안내", any(d[1] == "저장 완료" for d in after),
       [f"{d[0]}:{d[1]}" for d in after])
    ok("B 가 저장됨", _sha(b) != sha_b0)
    ok("A 는 그대로", _sha(a) == sha_a0)
    _pump(0.5)                                           # 끝난 저장 워커가 정리될 시간

    # 4) 저장 뒤 Ctrl+S 재입력 — 오류 창·예외가 없어야 한다(v221)
    n1, e1 = len(dialogs), len(errors)
    for _ in range(2):
        _press(table, Qt.Key_S, Qt.ControlModifier)
        _pump(0.3)
    bad = [f"{d[0]}:{d[1]}" for d in dialogs[n1:] if d[0] in ("critical", "warning")]
    ok("저장 뒤 Ctrl+S 에 오류 없음", not bad and len(errors) == e1,
       bad or (errors[-1].strip().splitlines()[-1] if len(errors) > e1 else ""))


def _land_on_a_value(view, table):
    """셀값란 복사를 볼 칸에 선다 → 그 칸 (r, c), 고를 칸이 없으면 None.

    예전엔 Alt+Down 한 번으로 '첫 변경 셀'에 섰다. 그 칸이 B 에만 있는 열·행이면 A 쪽이
    비어 셀값란도 비고, 앱은 멀쩡한데 '셀값란에 값이 뜸'이 실패해 릴리스가 막혔다. 게다가
    '첫'도 아니었다 — 비교가 끝나면 표가 포커스를 받으며 현재 셀을 본체에 보이는 첫 칸(틀
    고정 머리글·'변경점만 보기'로 숨은 행 다음, 실측 (1, 1)·(2, 1))으로 잡아 두어, Alt+Down 이
    그 다음부터 찾았다. 그래서:

      · 포커스를 **먼저** 준 뒤 현재 셀을 정한다 — 포커스가 현재 셀을 바꾸지 못하게.
      · diff 행렬에서 A 쪽 값이 있는 첫 변경 셀을 고르고, 그 **바로 앞 변경 셀**에 서 둔 채
        (첫 칸이면 아무 칸에도 서지 않은 채) Alt+Down 을 한 번 누른다. 착지는 여전히 실제
        키 경로다. 앞 칸은 정의상 A 쪽이 비어 있으므로 Alt+Down 이 안 먹으면 셀값란이 빈 채로
        남아 그대로 실패한다. 몇 번 눌러야 닿는지 세지 않으니 B 전용 열이 수천 행이어도 한 번이다.
      · 변경 셀이 전부 A 쪽이 빈 쌍(B 에 행만 더함)은 Alt+Down 으로 닿을 칸이 없다 — A 쪽 값이
        있는 첫 칸을 직접 고른다. 셀값란 Ctrl+C 는 그 칸이 바뀌었는지와 무관하다. 숨은 행도
        고른다: 그런 쌍은 값 있는 행이 전부 '변경점만 보기'·틀 고정으로 본체에서 숨어 있고
        (실측), 셀값란은 보이는지와 무관하게 선택 칸의 값을 보여 준다.

    값이 있는지는 셀값란과 같은 출처(model.display_text)로 본다.
    """
    from PyQt5.QtCore import Qt
    model = table.model()

    def has_value(rc):
        return bool(model.display_text(*rc).strip())

    table.setFocus()
    _pump()
    before = None
    for rc in view._change_stops():                          # Alt+Down 이 멈추는 그 목록
        if has_value(rc):
            for t in (view.panel_a.table, view.panel_b.table):   # 다음 변경의 기준은 A → B 순
                t.selectionModel().clear()
            view._nav_pos = None
            if before is not None:
                table._move_current_cell(*before)
            _pump()
            _press(table, Qt.Key_Down, Qt.AltModifier)
            return rc
        before = rc
    spot = next(((r, c) for r in range(model.data_rows)
                 for c in range(model.data_cols) if has_value((r, c))), None)
    if spot is not None:
        table._move_current_cell(*spot)
        _pump()
    return spot


def _drive3(win, a_src, b_src, workdir, dialogs, ok, timeout):
    """3파일 병합(P4V 방식) — 왼쪽 = B, 가운데·오른쪽 = A, 결과는 따로.

    오른쪽이 기준과 같으니 바뀐 곳은 모두 '왼쪽만 바뀜'이고 충돌이 없다. 열 때 자동 병합
    준비가 걸리고, 바뀐 시트를 모두 열어 본 뒤 저장하면 결과 파일만 생기고 가운데 원본은
    그대로여야 한다. 새 환경변수 없이 A/B 두 파일로 돈다.
    """
    ext_a, ext_b = os.path.splitext(a_src)[1], os.path.splitext(b_src)[1]
    left = _writable_copy(b_src, os.path.join(workdir, "L3" + ext_b))
    base = _writable_copy(a_src, os.path.join(workdir, "M3" + ext_a))
    right = _writable_copy(a_src, os.path.join(workdir, "R3" + ext_a))
    result = os.path.join(workdir, "OUT3" + ext_a)
    sha_m0 = _sha(base)
    view = win.open_merge3(left, base, right, result)

    def compared():
        return bool(view._matrix) and view.status.currentMessage().startswith("비교 완료")

    if not ok("3파일 비교 완료", _wait(compared, timeout), view.status.currentMessage()):
        return
    ok("3파일 충돌 없음(오른쪽 = 기준)", "충돌 0" in view.status.currentMessage(),
       view.status.currentMessage())
    if os.path.splitext(a_src)[1].lower() not in (".xlsx", ".xlsm"):
        # 3파일 저장은 가운데가 .xlsx/.xlsm 일 때만 한다 — 비교까지만 보고 끝낸다.
        ok("3파일 저장(가운데 형식이 저장 미지원 — 건너뜀)", True)
        return
    if len(view._sheet_names) > 1:
        if not ok("3파일 시트별 변경 판정", _wait(lambda: view._changed_sheets is not None,
                                             timeout)):
            return
        # 가운데(A)에 없는 시트는 병합 대상이 아니다 — 열어 볼 필요도 없다(저장 검사에서도 빠진다).
        for name in view._unvisited_changed_sheets() or []:
            view.sheet_tabs.setCurrentIndex(view._sheet_names.index(name))
            _wait(lambda n=name: view._current_sheet == n and compared(), timeout)
    staged = sum(len(s["staged"]) for s in view._sheet_cache.values()) + len(view._staged)
    if not staged:
        ok("3파일 저장(바뀐 곳 없음 — 건너뜀)", True)
        return
    n0 = len(dialogs)
    from excelmerge.merge3_build import build_merge3_patches
    sheets = [s for s in view._sheets_to_write() if s[4]]
    decided = len(sheets)
    styles = sum(_expected_style_reads(*build_merge3_patches(matrix, rows, cols, choices))
                 for name, matrix, rows, cols, choices in sheets)
    s0, sheets_m = _scopes_now(), _worksheet_count(base)
    # 실제 A/B 는 시트·열 구성이 다를 수 있어(B 에만 있는 시트·열) '포함되지 않는 변경 내용' 을 묻기도 한다.
    view._save()
    # 저장이 끝나거나, 저장하지 않고 알림·질문을 띄우면 멈춘다 — 그 창이 곧 실패 사유다.
    _wait(lambda: any(d[1] == "저장 완료" or d[0] in ("critical", "warning")
                      or (d[0] == "question" and d[1] not in _ACCEPTED_QUESTIONS)
                      or d[1] == "저장할 수 없는 형식" for d in dialogs[n0:])
          or (not view._saving_now() and view.status.currentMessage().startswith("저장 취소됨")),
          timeout)
    if any(d[1] == "저장 완료" for d in dialogs[n0:]):
        _note_native_save("3파일 저장", s0, {"promote": decided, "order_scan": decided * sheets_m,
                                             "formula_scan": decided * sheets_m,
                                             "cell_styles": styles})
    after = dialogs[n0:]
    ok("3파일 저장 완료", any(d[1] == "저장 완료" for d in after),
       [f"{d[0]}:{d[1]}:{d[2][:80]}" for d in after])
    ok("3파일 결과 파일 생김", os.path.isfile(result))
    ok("3파일 가운데 원본은 그대로", _sha(base) == sha_m0)


def _drive_value_notes(win, workdir, ok, timeout):
    """값은 같고 수식만 다른 두 파일 — 뒤에서 확인한 값 외 차이가 상태바 · 필터 · 셀 색 · 이동에 나와야 하고,
    '수식 포함' 을 켜면 병합되어야 한다."""
    import zipfile

    from PyQt5.QtCore import Qt

    from excelmerge.theme import DIFF_COLORS
    a, b = (_xlsx(os.path.join(workdir, "NOTES_%d.xlsx" % n), {"Order": [["Item", "Qty", "Total"]] + [
        [i, i * 3, ("B%d*%s" % (i + 1, "(1+1)" if n and i in (4, 9) else "2"), i * 6)] for i in range(1, 13)]})
        for n in (0, 1))
    view = win.open_file_compare(a, b)
    if not ok("값 외 차이: 상태바", _wait(lambda: "  | 값 외 차이: 수식 2개" in view.status.currentMessage(), timeout),
              view.status.currentMessage()):
        return
    table = view.panel_b.table
    shown = [r for r in range(1, 13) if not table.isRowHidden(r)]
    ok("값 외 차이: 변경이 없으면 '변경점만 보기' 에 나온다", shown == [4, 9], shown)
    model = table.model()
    ok("값 외 차이: 셀 색과 툴팁", model.data(model.index(4, 2), Qt.BackgroundRole) == DIFF_COLORS["noted"]
       and "B: =B5*(1+1)" in str(model.data(model.index(4, 2), Qt.ToolTipRole)))
    _press(view.panel_a.table, Qt.Key_Down, Qt.AltModifier)
    ok("값 외 차이: 이동", view.status.currentMessage().startswith("값 외 차이 1/2: 수식"), view.status.currentMessage())
    # 이동한 셀(5행)의 수식을 B 에 병합한다 — 값만 저장하면 B 의 수식이 사라진다
    view.formula_btn.click()
    _press(view.panel_a.table, Qt.Key_Right, Qt.AltModifier)
    _press(view.panel_a.table, Qt.Key_S, Qt.ControlModifier)
    saved = _wait(lambda: (4, 2) in view._merged_cells and "다시 비교함" in view.status.currentMessage(), timeout)
    with zipfile.ZipFile(b) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode("utf-8")
    ok("수식 포함: 수식째 저장", saved and "<f>B5*2</f>" in xml and "<f>B10*(1+1)</f>" in xml, view.status.currentMessage())


# ── 진입점 ──────────────────────────────────────────────────────────────────

def main(argv=None) -> int:
    """exe 진입점에서 부른다. 결과는 JSON 으로 — 창 없는(windowed) exe 라 표준 출력이 없다."""
    argv = sys.argv if argv is None else argv
    i = argv.index(FLAG)
    try:
        a_src, b_src, out = argv[i + 1], argv[i + 2], argv[i + 3]
    except IndexError:
        return 2
    t0 = time.time()
    from PyQt5.QtWidgets import QApplication
    app = QApplication.instance() or QApplication(argv[:1])
    app.setStyle("Fusion")
    from excelmerge import __version__
    from excelmerge import native as _native
    native_info = _native.describe()          # 네이티브 모듈 상태 — 결과 JSON 맨 앞에 둔다
    # 모드 1 · strict 에서 네이티브를 못 불러오거나 정답 호출이 틀리면 자체 점검 실패(V1-02)
    native_info["line"] = _native.describe_line(native_info)
    work = tempfile.mkdtemp(prefix="excelmerge_selfcheck_work_")
    try:
        try:
            checks = run_checks(os.path.abspath(a_src), os.path.abspath(b_src), work)
        except Exception:
            checks = [{"name": "점검 자체가 실패", "ok": False,
                       "detail": traceback.format_exc()}]
        result = {"native": native_info, "version": __version__, "seconds": round(time.time() - t0, 1),
                  "ok": all(c["ok"] for c in checks) and native_info["ok"], "checks": checks,
                  "native_saves": list(_NATIVE_SAVES), "native_reads": list(_NATIVE_READS)}
        with open(out, "w", encoding="utf-8") as f:
            json.dump(result, f, ensure_ascii=False, indent=2)
        return 0 if result["ok"] else 1
    finally:
        shutil.rmtree(work, ignore_errors=True)
        _remove_isolated_appdata()


def _remove_isolated_appdata():
    """isolate_environment 가 만든 임시 APPDATA 를 지운다 — 그 폴더일 때만.

    진단 로그 파일이 열려 있으면 윈도우가 지우기를 거부하므로 핸들러부터 닫는다.
    """
    d = os.environ.get("APPDATA", "")
    if not os.path.basename(d).startswith("excelmerge_selfcheck_"):
        return
    import logging
    lg = logging.getLogger("excelmerge")
    for h in list(lg.handlers):
        try:
            h.close()
        except Exception:
            pass
        lg.removeHandler(h)
    shutil.rmtree(d, ignore_errors=True)
