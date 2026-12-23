# -*- coding: utf-8 -*-
"""Shared helpers for the read-port tests (read design memo v2, section 12).

Synthetic workbooks only (public repo: no game data). Provides
  - a raw workbook builder with control over cell types, shared and rich strings, number
    formats (cellXfs), date1904, chartsheets, hidden sheets and extra parts,
  - the oracle-isolation helpers (12.1): expected values come from the unchanged Python
    pipeline with empty caches and no in-flight load,
  - access to the native module and its test-variant probes.
"""
import io
import os
import zipfile

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

# cellXfs index -> numFmtId, used by style="..." (s attribute). Custom formats start at 164.
XF_GENERAL, XF_DATE, XF_TIME, XF_DATETIME, XF_MMSS, XF_HMMSS_DUR, XF_MMSS0 = 0, 1, 2, 3, 4, 5, 6
XF_CUSTOM_DATE, XF_CUSTOM_DUR, XF_CUSTOM_HHMM, XF_PERCENT, XF_TEXT = 7, 8, 9, 10, 11
DEFAULT_XFS = [0, 14, 21, 22, 45, 46, 47, 164, 165, 166, 10, 49]
DEFAULT_NUMFMTS = [(164, "yyyy-mm-dd"), (165, "[h]:mm:ss"), (166, "hh:mm")]
DATE_XFS = {"14": XF_DATE, "21": XF_TIME, "22": XF_DATETIME, "45": XF_MMSS, "46": XF_HMMSS_DUR,
            "47": XF_MMSS0, "custom_date": XF_CUSTOM_DATE, "custom_dur": XF_CUSTOM_DUR,
            "custom_hhmm": XF_CUSTOM_HHMM}


def col_letter(ci):
    """1-based column index -> letters."""
    s = ""
    while ci > 0:
        ci, r = divmod(ci - 1, 26)
        s = chr(65 + r) + s
    return s


def ref(r, c):
    """0-based (row, col) -> A1 reference."""
    return "%s%d" % (col_letter(c + 1), r + 1)


def esc(s):
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")


# ── cells ──────────────────────────────────────────────────────────────────────

def num(r, c, v, s=None):
    """Number cell; v is the raw <v> text (str) or a float/int (written with repr)."""
    text = v if isinstance(v, str) else repr(float(v)) if isinstance(v, float) else str(v)
    return (r, c, '<c r="%s"%s><v>%s</v></c>' % (ref(r, c), _s(s), text))


def sst(r, c, idx, s=None):
    return (r, c, '<c r="%s" t="s"%s><v>%d</v></c>' % (ref(r, c), _s(s), idx))


def istr(r, c, text, s=None):
    return (r, c, '<c r="%s" t="inlineStr"%s><is><t xml:space="preserve">%s</t></is></c>'
            % (ref(r, c), _s(s), esc(text)))


def fstr(r, c, text, formula="A1", s=None):
    """Formula with a cached string (t="str")."""
    return (r, c, '<c r="%s" t="str"%s><f>%s</f><v>%s</v></c>' % (ref(r, c), _s(s), esc(formula), esc(text)))


def fnum(r, c, v=None, formula="1+1", s=None):
    """Formula with a cached number, or none (v=None)."""
    vv = "" if v is None else "<v>%s</v>" % v
    return (r, c, '<c r="%s"%s><f>%s</f>%s</c>' % (ref(r, c), _s(s), esc(formula), vv))


def boolean(r, c, v):
    return (r, c, '<c r="%s" t="b"><v>%s</v></c>' % (ref(r, c), v))


def err(r, c, code="#N/A"):
    return (r, c, '<c r="%s" t="e"><v>%s</v></c>' % (ref(r, c), esc(code)))


def dcell(r, c, iso):
    return (r, c, '<c r="%s" t="d"><v>%s</v></c>' % (ref(r, c), esc(iso)))


def raw(r, c, xml):
    return (r, c, xml)


def styled_empty(r, c, s=1):
    return (r, c, '<c r="%s" s="%d"/>' % (ref(r, c), s))


def _s(s):
    return "" if s is None else ' s="%d"' % s


def sheet_xml(cells, dimension=None):
    """Worksheet XML from (row, col, xml) cells; rows grouped and ordered."""
    rows = {}
    for r, c, x in cells:
        rows.setdefault(r, []).append((c, x))
    body = "".join('<row r="%d">%s</row>' % (r + 1, "".join(x for _c, x in sorted(cs)))
                   for r, cs in sorted(rows.items()))
    dim = '<dimension ref="%s"/>' % dimension if dimension else ""
    return (DECL + '<worksheet xmlns="%s" xmlns:r="%s">%s<sheetData>%s</sheetData></worksheet>'
            % (MAIN, REL, dim, body)).encode("utf-8")


CHART_XML = (DECL + '<chartsheet xmlns="%s" xmlns:r="%s"><sheetViews><sheetView workbookViewId="0"/>'
             '</sheetViews></chartsheet>' % (MAIN, REL)).encode("utf-8")


def styles_xml(xfs=None, numfmts=None):
    xfs = DEFAULT_XFS if xfs is None else xfs
    numfmts = DEFAULT_NUMFMTS if numfmts is None else numfmts
    nf = "".join('<numFmt numFmtId="%d" formatCode="%s"/>' % (i, esc(code)) for i, code in numfmts)
    xf = "".join('<xf numFmtId="%d" fontId="0" fillId="0" borderId="0" xfId="0"%s/>'
                 % (n, ' applyNumberFormat="1"' if n else "") for n in xfs)
    return (DECL + '<styleSheet xmlns="%s">%s<fonts count="1"><font><sz val="11"/><name val="Calibri"/>'
            '</font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill>'
            '<patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders>'
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            '<cellXfs count="%d">%s</cellXfs></styleSheet>'
            % (MAIN, ('<numFmts count="%d">%s</numFmts>' % (len(numfmts), nf)) if numfmts else "",
               len(xfs), xf)).encode("utf-8")


def shared_xml(strings):
    """strings: list of str (plain) or list of str (rich runs)."""
    items = []
    for s in strings:
        if isinstance(s, list):
            items.append("<si>%s</si>" % "".join('<r><t xml:space="preserve">%s</t></r>' % esc(x) for x in s))
        else:
            items.append('<si><t xml:space="preserve">%s</t></si>' % esc(s))
    return (DECL + '<sst xmlns="%s" count="%d" uniqueCount="%d">%s</sst>'
            % (MAIN, len(items), len(items), "".join(items))).encode("utf-8")


def book_members(sheets, shared=None, xfs=None, numfmts=None, date1904=False, states=None,
                 extra=None, name_attr=None):
    """Members of a workbook.

    sheets: list of (name, xml_bytes_or_cells_or_"chart"). cells = list of (r, c, xml).
    states: {name: "hidden"|"veryHidden"}; extra: {member: bytes}; name_attr: {name: raw
    name attribute text} to write a name differently (entities).
    """
    states = states or {}
    name_attr = name_attr or {}
    ct_over, wb_sheets, rels, members = [], [], [], {}
    for i, (name, body) in enumerate(sheets):
        n = i + 1
        if isinstance(body, (bytes, bytearray)) or isinstance(body, list):
            data = body if isinstance(body, (bytes, bytearray)) else sheet_xml(body)
            part, ctype, rtype = ("worksheets/sheet%d.xml" % n,
                                  "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
                                  "worksheet")
        elif body == "chart":
            data = CHART_XML
            part, ctype, rtype = ("chartsheets/sheet%d.xml" % n,
                                  "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml",
                                  "chartsheet")
        else:
            raise ValueError(body)
        members["xl/" + part] = data
        ct_over.append('<Override PartName="/xl/%s" ContentType="%s"/>' % (part, ctype))
        st = ' state="%s"' % states[name] if name in states else ""
        wb_sheets.append('<sheet name="%s" sheetId="%d"%s r:id="rId%d"/>'
                         % (name_attr.get(name, esc(name)), n, st, n))
        rels.append('<Relationship Id="rId%d" Type="%s/%s" Target="%s"/>' % (n, REL, rtype, part))
    k = len(sheets)
    rels.append('<Relationship Id="rId%d" Type="%s/styles" Target="styles.xml"/>' % (k + 1, REL))
    ct_over.append('<Override PartName="/xl/styles.xml" ContentType="application/'
                   'vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>')
    members["xl/styles.xml"] = styles_xml(xfs, numfmts)
    if shared is not None:
        rels.append('<Relationship Id="rId%d" Type="%s/sharedStrings" Target="sharedStrings.xml"/>'
                    % (k + 2, REL))
        ct_over.append('<Override PartName="/xl/sharedStrings.xml" ContentType="application/'
                       'vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>')
        members["xl/sharedStrings.xml"] = shared_xml(shared)
    pr = '<workbookPr date1904="1"/>' if date1904 else ""
    members["xl/workbook.xml"] = (DECL + '<workbook xmlns="%s" xmlns:r="%s">%s<sheets>%s</sheets></workbook>'
                                  % (MAIN, REL, pr, "".join(wb_sheets))).encode("utf-8")
    members["xl/_rels/workbook.xml.rels"] = (DECL + '<Relationships xmlns="%s">%s</Relationships>'
                                             % (PKG_REL, "".join(rels))).encode("utf-8")
    members["_rels/.rels"] = (DECL + '<Relationships xmlns="%s"><Relationship Id="rId1" Type="%s/'
                              'officeDocument" Target="xl/workbook.xml"/></Relationships>'
                              % (PKG_REL, REL)).encode("utf-8")
    members["[Content_Types].xml"] = (
        DECL + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        + "".join(ct_over) + "</Types>").encode("utf-8")
    if extra:
        members.update(extra)
    return members


def write_book(path, sheets, **kw):
    """Writes a workbook (see book_members) and returns str(path)."""
    bio = io.BytesIO()
    with zipfile.ZipFile(bio, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in book_members(sheets, **kw).items():
            z.writestr(name, data)
    with open(path, "wb") as f:
        f.write(bio.getvalue())
    return str(path)


# ── oracle isolation (memo 12.1) ─────────────────────────────────────────────

def assert_cache_isolated():
    from excelmerge import loaders
    with loaders._values_cache_lock:
        assert not loaders._values_cache, "values cache not empty"
        assert not loaders._values_loading, "an in-flight load exists"


def clear_caches():
    """Empties the values cache, the sheet-names cache and the pair cache."""
    from excelmerge import folder_compare, loaders
    loaders.clear_values_cache()
    loaders._sheet_names_cache.clear()
    folder_compare._pair_equal_cache.clear()
    assert_cache_isolated()


def oracle_values(path, sheet=None):
    """The unchanged Python pipeline (_load_values_pass: python-calamine, then openpyxl),
    called directly: no cache, no native."""
    from excelmerge import loaders
    return loaders._load_values_pass(str(path), None, sheet)


def py_calamine_cells(path, sheet=None):
    """(sheet_names, rows) from python-calamine exactly as _load_values_calamine reads them,
    without stringification (error cells filled in); raises what python-calamine raises."""
    from excelmerge import loaders
    cal = loaders._get_calamine()
    wb = cal.load_workbook(str(path))
    try:
        names = list(wb.sheet_names)
        if sheet is None:
            name = names[0] if names else None
        elif sheet in names:
            name = sheet
        else:
            return names, []
        if name is None:
            return names, []
        rows = wb.get_sheet_by_name(name).to_python(skip_empty_area=False)
        return names, loaders._fill_errors(rows, str(path), name)
    finally:
        wb.close()


def py_text(v):
    """_cell_to_str of one python-calamine value, or ('raise', type) when it raises."""
    from excelmerge import loaders
    try:
        return loaders._cell_to_str(v)
    except Exception as e:  # noqa: BLE001
        return ("raise", type(e).__name__)


# ── gate code (memo 8.3) ─────────────────────────────────────────────────────

ZERO = {"attempts": 0, "completions": 0, "refused": {}, "unavailable": 0, "stale": 0,
        "incompatible": 0, "error": {}, "bypass": {}}


def op_counts(counters, op):
    c = dict(ZERO)
    c.update(counters.get(op, {}))
    return c


def gate_problems(counters, expected, bypass=None):
    """Gate rules 1-3 of memo 8.3 for one supported case.

    expected: {op: n} with n > 0 for every enabled op (positive, exact execution);
    bypass: {op: {reason: n}} the bypasses the case must show (every bypass accounted).
    Returns a list of problems; [] = the gate passes.
    """
    problems = []
    for op, n in expected.items():
        c = op_counts(counters, op)
        if n <= 0:
            problems.append("%s: expected count must be > 0" % op)
        if c["attempts"] != n or c["completions"] != n:
            problems.append("%s: attempts %d completions %d != expected %d"
                            % (op, c["attempts"], c["completions"], n))
        if c["refused"] or c["error"] or c["unavailable"] or c["stale"] or c["incompatible"]:
            problems.append("%s: unexpected outcomes %r" % (op, {k: c[k] for k in (
                "refused", "error", "unavailable", "stale", "incompatible")}))
    want_bypass = bypass or {}
    for op in set(counters) | set(want_bypass):
        got = op_counts(counters, op)["bypass"]
        if got != want_bypass.get(op, {}):
            problems.append("%s: bypass %r != expected %r" % (op, got, want_bypass.get(op, {})))
    return problems


# ── native access ─────────────────────────────────────────────────────────────

def native_read():
    """excelmerge._native when it carries the read functions, else None."""
    try:
        from excelmerge import _native
    except Exception:  # noqa: BLE001
        return None
    return _native if hasattr(_native, "read_open") else None


def need_read():
    import pytest
    m = native_read()
    if m is None:
        if os.environ.get("EXCELMERGE_NATIVE") in ("1", "strict"):
            pytest.fail("native read functions required in EXCELMERGE_NATIVE=%s"
                        % os.environ.get("EXCELMERGE_NATIVE"))
        pytest.skip("native read functions not built")
    return m


def need_read_test_build():
    import pytest
    m = need_read()
    if not hasattr(m, "read_probe"):
        pytest.skip("read probes only in the test-hooks build")
    return m
