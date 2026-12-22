# -*- coding: utf-8 -*-
"""Shared helpers for the S1 native tests (design memo v4, sections 3 and 7).

Synthetic worksheets only (public repo: no game data). Provides
  - sheet / workbook builders (in-memory zip, valid enough for the oracles),
  - a clean-sheet generator whose output must be inside grammar G and CLEAN,
  - model-level and byte-level mutators,
  - the mutation harness that checks "inside G => lxml parses" (validator gate) and
    P-NFC (native CLEAN => the Python oracle returns [] without an exception).

The oracles are the unchanged Python functions: after the port they live in
xlsx_writer as *_py; before it, the public names are the oracles themselves.
"""
import io
import random
import zipfile

from lxml import etree

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
X14AC = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"

DECL = b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
ROOT_OPEN = ('<worksheet xmlns="%s" xmlns:r="%s">' % (MAIN, REL)).encode()


def oracle(name):
    """The Python oracle for one ported function (xlsx_writer.<name>_py after the port)."""
    from excelmerge import xlsx_writer as xw
    return getattr(xw, name + "_py", None) or getattr(xw, name)


def sheet(body, decl=DECL, root_open=ROOT_OPEN, before=b"", after=b""):
    """A worksheet with the given sheetData body (str or bytes)."""
    if isinstance(body, str):
        body = body.encode("utf-8")
    return (decl + root_open + before + b"<sheetData>" + body + b"</sheetData>" + after
            + b"</worksheet>")


def col_letter(ci):
    s = ""
    while ci > 0:
        ci, r = divmod(ci - 1, 26)
        s = chr(65 + r) + s
    return s


# ── workbook / zip builders ──────────────────────────────────────────────────

def _content_types(n):
    over = "".join(
        '<Override PartName="/xl/worksheets/sheet%d.xml" ContentType="application/'
        'vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' % (i + 1)
        for i in range(n))
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.'
            'relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-'
            'officedocument.spreadsheetml.sheet.main+xml"/>' + over + '</Types>').encode()


def workbook_members(sheets, names=None):
    """Members of a minimal workbook: sheets = list of worksheet XML bytes."""
    names = names or ["Sheet%d" % (i + 1) for i in range(len(sheets))]
    wb = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
          '<workbook xmlns="%s" xmlns:r="%s"><sheets>' % (MAIN, REL)
          + "".join('<sheet name="%s" sheetId="%d" r:id="rId%d"/>' % (n, i + 1, i + 1)
                    for i, n in enumerate(names))
          + '</sheets></workbook>').encode()
    rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + "".join('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/'
                      'officeDocument/2006/relationships/worksheet" Target="worksheets/'
                      'sheet%d.xml"/>' % (i + 1, i + 1) for i in range(len(sheets)))
            + '</Relationships>').encode()
    root_rels = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                 b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/'
                 b'relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.'
                 b'org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"'
                 b'/></Relationships>')
    m = {"[Content_Types].xml": _content_types(len(sheets)), "_rels/.rels": root_rels,
         "xl/workbook.xml": wb, "xl/_rels/workbook.xml.rels": rels}
    for i, s in enumerate(sheets):
        m["xl/worksheets/sheet%d.xml" % (i + 1)] = s
    return m


def zip_bytes(members, compression=zipfile.ZIP_STORED):
    bio = io.BytesIO()
    with zipfile.ZipFile(bio, "w", compression) as z:
        for name, data in members.items():
            z.writestr(name, data)
    return bio.getvalue()


def write_workbook(path, sheets, names=None, compression=zipfile.ZIP_DEFLATED):
    with open(path, "wb") as f:
        f.write(zip_bytes(workbook_members(sheets, names), compression))
    return str(path)


def scan_zip(sheets):
    """BytesIO of a zip holding only xl/worksheets/sheetN.xml (enough for N2/N3)."""
    return io.BytesIO(zip_bytes({"xl/worksheets/sheet%d.xml" % (i + 1): s
                                 for i, s in enumerate(sheets)}))


def run_oracle(fn, *args, **kw):
    """('ok', result) or ('raise', exception type name)."""
    try:
        return "ok", fn(*args, **kw)
    except Exception as e:  # noqa: BLE001 - the oracle's own exceptions are the data
        return "raise", type(e).__name__


def lxml_parses(data):
    try:
        etree.fromstring(data)
        return True
    except Exception:  # noqa: BLE001
        return False


# ── clean generator (model) ─────────────────────────────────────────────────
# model = {"head": dict, "rows": [ {"r": int, "attrs": str, "cells": [cell]} ]}
# cell  = {"col": int, "kind": "num"|"str"|"inline"|"rich"|"formula"|"empty"|"shared_m"
#          |"shared_f"|"array", ...}

_TEXTS = ["x", "hello", "&amp;&lt;&gt;", "&#13;&#x41;", "a b", "  ", "가나", "&quot;q&apos;",
          "\t tab", "1.5", "=", "]]", "line\nbreak"]


def gen_clean(rng, max_rows=8, max_cols=6):
    rows = []
    r = 0
    si = 0
    for _ in range(rng.randint(0, max_rows)):
        r += rng.randint(1, 3)
        cols = sorted(rng.sample(range(1, max_cols + 1), rng.randint(0, max_cols)))
        cells = []
        for c in cols:
            kind = rng.choice(["num", "str", "inline", "rich", "formula", "empty", "array"])
            cells.append({"col": c, "kind": kind, "text": rng.choice(_TEXTS),
                          "num": str(rng.randint(0, 999))})
        rows.append({"r": r, "attrs": rng.choice(["", ' spans="1:6"', ' x14ac:dyDescent="0.25"',
                                                   ' ht="15" customHeight="1"']),
                     "cells": cells})
    # shared groups: a vertical run in one column across consecutive rows
    for _ in range(rng.randint(0, 2)):
        if len(rows) < 2:
            break
        col = max_cols + 1 + si
        start = rng.randint(0, len(rows) - 2)
        n = rng.randint(2, min(4, len(rows) - start))
        top, bot = rows[start]["r"], rows[start + n - 1]["r"]
        rng_ref = ("%s%d:%s%d" % (col_letter(col), top, col_letter(col), bot))
        if rng.random() < 0.3:
            rng_ref = "%s%d:%s%d" % (col_letter(col), bot, col_letter(col), top)
        for k in range(n):
            cell = {"col": col, "kind": "shared_m" if k == 0 else "shared_f", "si": str(si),
                    "ref": rng_ref, "body": rng.choice(["A1+1", "SUM(A1:B1)", " B2*2 ",
                                                         "&amp;A1"]), "num": str(k)}
            rows[start + k]["cells"].append(cell)
        si += 1
    for row in rows:
        row["cells"].sort(key=lambda c: c["col"])
    head = {"decl": rng.choice([0, 1, 2, 3]), "prefixed": rng.random() < 0.15,
            "mc": rng.random() < 0.4, "comments": rng.random() < 0.3,
            "ws": rng.choice(["", "\n", "\n  ", " \t"]), "crlf": rng.random() < 0.3,
            "extra": rng.random() < 0.5}
    return {"head": head, "rows": rows}


def render(model):
    h = model["head"]
    p = "x:" if h["prefixed"] else ""
    ws = h["ws"]
    nl = "\r\n" if h["crlf"] else "\n"
    decl = ["", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + nl,
            "<?xml version='1.0'?>" + nl,
            '<?xml version="1.0" encoding="utf-8"?>' + nl][h["decl"]]
    if h["prefixed"]:
        root_ns = ' xmlns:x="%s"' % MAIN
    else:
        root_ns = ' xmlns="%s"' % MAIN
    root_ns += ' xmlns:r="%s"' % REL
    if h["mc"]:
        root_ns += ' xmlns:mc="%s" mc:Ignorable="x14ac" xmlns:x14ac="%s"' % (MC, X14AC)
    out = [decl]
    if h["comments"]:
        out.append("<!-- before root -->" + nl)
    out.append("<%sworksheet%s>" % (p, root_ns))
    if h["extra"]:
        out.append('<%sdimension ref="A1"/><%ssheetViews><%ssheetView workbookViewId="0"/>'
                   '</%ssheetViews>' % (p, p, p, p))
    if h["comments"]:
        out.append("<!-- inside root, outside sheetData -->")
    out.append("<%ssheetData>" % p)
    for row in model["rows"]:
        attrs = row["attrs"]
        if "x14ac" in attrs and not h["mc"]:
            attrs = ""
        out.append(ws + '<%srow r="%s"%s>' % (p, row["r"], attrs))
        for c in row["cells"]:
            out.append(ws + _render_cell(c, row["r"], p))
        out.append(ws + "</%srow>" % p)
    out.append(ws + "</%ssheetData>" % p)
    if h["extra"]:
        out.append('<%spageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3"'
                   ' footer="0.3"/>' % p)
    out.append("</%sworksheet>" % p)
    if h["comments"]:
        out.append(nl + "<!-- after root -->")
    return "".join(out).encode("utf-8")


def _render_cell(c, r, p):
    ref = "%s%s" % (col_letter(c["col"]), r)
    k = c["kind"]
    if k == "num":
        return '<%sc r="%s"><%sv>%s</%sv></%sc>' % (p, ref, p, c["num"], p, p)
    if k == "str":
        return '<%sc r="%s" t="s"><%sv>%s</%sv></%sc>' % (p, ref, p, c["num"], p, p)
    if k == "inline":
        return ('<%sc r="%s" t="inlineStr"><%sis><%st>%s</%st></%sis></%sc>'
                % (p, ref, p, p, c["text"], p, p, p))
    if k == "rich":
        return ('<%sc r="%s" t="inlineStr"><%sis><%sr><%srPr><%sb/><%ssz val="11"/></%srPr>'
                '<%st>%s</%st></%sr><%sr><%st> b</%st></%sr></%sis></%sc>'
                % (p, ref, p, p, p, p, p, p, p, c["text"], p, p, p, p, p, p, p, p))
    if k == "formula":
        return '<%sc r="%s"><%sf>A1+1</%sf><%sv>%s</%sv></%sc>' % (p, ref, p, p, p, c["num"], p, p)
    if k == "array":
        return ('<%sc r="%s"><%sf t="array" ref="%s">SUM(A1:A2)</%sf><%sv>1</%sv></%sc>'
                % (p, ref, p, ref, p, p, p, p))
    if k == "shared_m":
        return ('<%sc r="%s"><%sf t="shared" ref="%s" si="%s">%s</%sf><%sv>%s</%sv></%sc>'
                % (p, ref, p, c["ref"], c["si"], c["body"], p, p, c["num"], p, p))
    if k == "shared_f":
        return ('<%sc r="%s"><%sf t="shared" si="%s"/><%sv>%s</%sv></%sc>'
                % (p, ref, p, c["si"], p, c["num"], p, p))
    return '<%sc r="%s" s="1"/>' % (p, ref)


# ── mutators ──────────────────────────────────────────────────────────────────

_BYTES = [b"<", b">", b"&", b";", b'"', b"'", b"/", b"=", b"!", b"?", b"-", b"[", b"]",
          b"\x00", b"\x01", b"\r", b"\t", b"\n", b" ", b"a", b"Z", b"0", b"9", b":",
          b"\xff", b"\xc3\xa9", b"\xef\xbf\xbe", b"\xed\xa0\x80", b"&#", b"&amp;", b"]]>", b"--",
          b"&#0;", b"&#x110000;", b"xmlns", b"\xef\xbb\xbf"]

_INSERTS = [b"<!--c-->", b"<?pi x?>", b"<![CDATA[x]]>", b"<!DOCTYPE a>", b"<!--a\x01b-->",
            b"<!-- a -- b -->", b"<!--x--->", b"<x/>", b"</x>", b"<c r=\"A1\"/>", b"<row r=\"1\"/>",
            b"&foo;", b"&#13;", b"\r\n", b"<?xml version=\"1.0\"?>", b'<q:x xmlns:q=""/>',
            b'<p xmlns:p="http://www.w3.org/XML/1998/namespace"/>', b"<" + b"a" * 70 + b"/>"]


def _respell(rng, s):
    return rng.choice(["0" + s, s.lower(), "+" + s, " " + s, s + " ", "$" + s, s + "x",
                       "", "A" + s, "AAAA" + s, s.replace("1", "١")])


def mutate_model(rng, model):
    """One model-level mutation, in place. Returns its name."""
    rows = model["rows"]
    choice = rng.randrange(14)
    cells = [(ri, ci) for ri, row in enumerate(rows) for ci in range(len(row["cells"]))]
    if choice == 0 and len(rows) >= 2:
        i, j = rng.sample(range(len(rows)), 2)
        rows[i], rows[j] = rows[j], rows[i]
        return "swap_rows"
    if choice == 1 and rows:
        rows.insert(rng.randrange(len(rows) + 1), dict(rng.choice(rows)))
        return "dup_row"
    if choice == 2 and rows:
        row = rng.choice(rows)
        if len(row["cells"]) >= 2:
            i, j = rng.sample(range(len(row["cells"])), 2)
            row["cells"][i], row["cells"][j] = row["cells"][j], row["cells"][i]
            return "swap_cells"
    if choice == 3 and cells:
        ri, ci = rng.choice(cells)
        rows[ri]["cells"].insert(ci, dict(rows[ri]["cells"][ci]))
        return "dup_cell"
    if choice == 4 and rows:
        row = rng.choice(rows)
        row["r"] = _respell(rng, str(row["r"]))
        return "respell_row"
    shared = [(ri, ci) for ri, ci in cells if rows[ri]["cells"][ci]["kind"].startswith("shared")]
    masters = [(ri, ci) for ri, ci in shared if rows[ri]["cells"][ci]["kind"] == "shared_m"]
    if choice == 5 and shared:
        ri, ci = rng.choice(shared)
        c = rows[ri]["cells"][ci]
        c["si"] = rng.choice(["", "01", " 0", "1", "x", "999999999", "1000000000"])
        return "si_change"
    if choice == 6 and masters:
        ri, ci = rng.choice(masters)
        rows[ri]["cells"][ci]["kind"] = "shared_f"
        return "remove_master"
    if choice == 7 and shared:
        ri, ci = rng.choice(shared)
        rows[ri]["cells"][ci]["kind"] = "shared_m"
        return "second_master"
    if choice == 8 and masters:
        ri, ci = rng.choice(masters)
        rows[ri]["cells"][ci]["body"] = rng.choice(["", "  ", "&#32;", "　", "\t\n"])
        return "blank_master"
    if choice == 9 and masters:
        ri, ci = rng.choice(masters)
        c = rows[ri]["cells"][ci]
        a, _, b = c["ref"].partition(":")
        c["ref"] = rng.choice(["$" + a + ":" + b, a + ":irrelevant:" + b, "Sheet1!" + c["ref"],
                               b + ":" + a, a, a + "suffix", "AAAA1", a.lower() + ":" + b])
        return "ref_change"
    if choice == 10 and cells:
        ri, ci = rng.choice(cells)
        c = rows[ri]["cells"][ci]
        c["col"] = rng.choice([c["col"] + 1, max(1, c["col"] - 1), 18279, 703])
        return "move_cell"
    if choice == 11 and cells:
        ri, ci = rng.choice(cells)
        c = rows[ri]["cells"][ci]
        c["kind"] = "array"
        return "to_array"
    if choice == 12:
        model["head"]["prefixed"] = not model["head"]["prefixed"]
        return "toggle_prefix"
    model["head"]["crlf"] = not model["head"]["crlf"]
    return "toggle_crlf"


_XML_ATTRS = [b' xml:id="2"', b' xml:id="dup"', b' xml:id="ok"', b' xml:id=""', b' xml:lang="ko"',
              b' xml:space="preserve"', b' xml:space="bogus"', b' xml:base="x/"', b' xml:other="1"']


def _start_tag_ends(data):
    """Offsets of '>' that close a start tag (empty-tag '/' handled by the caller)."""
    out = []
    i = data.find(b"<")
    while i >= 0:
        j = data.find(b">", i)
        if j < 0:
            break
        c = data[i + 1:i + 2]
        if c not in (b"/", b"!", b"?", b""):
            out.append(j)
        i = data.find(b"<", j)
    return out


def mutate_xml_attr(rng, data):
    """V3-01 family: one or two XML-namespace attributes on start tags (two copies of
    xml:id="dup" on different elements give a document-wide duplicate)."""
    ends = _start_tag_ends(data)
    if not ends:
        return data + b" ", "xml_attr_none"
    attr = rng.choice(_XML_ATTRS)
    picks = sorted(rng.sample(ends, min(len(ends), rng.choice([1, 2]))), reverse=True)
    for j in picks:
        k = j - 1 if data[j - 1:j] == b"/" else j
        data = data[:k] + attr + data[k:]
    return data, "xml_attr"


def mutate_whitespace(rng, data):
    """V3-02 family: a whitespace run at the 1 MiB cap or one byte over, placed in
    sheetData, a row, a cell, as a child tail, or in the prolog; or text inside an S5
    run-property element."""
    if rng.random() < 0.5 and b"<b/>" in data:
        return data.replace(b"<b/>", rng.choice([b"<b> </b>", b"<b>x</b>", b"<b>\n</b>"]), 1), "rpr_text"
    size = (1 << 20) + rng.choice([0, 1])
    ws = rng.choice([b" ", b"\n", b"\t"]) * size
    targets = [m for m in (data.find(b"<sheetData>") + len(b"<sheetData>") if b"<sheetData>" in data else -1,
                           data.find(b"</row>") + len(b"</row>") if b"</row>" in data else -1,
                           data.find(b"<c ") if b"<c " in data else -1)
               if m >= 0]
    pos = rng.choice(targets) if targets else 0
    return data[:pos] + ws + data[pos:], "ws_%s" % ("cap" if size == 1 << 20 else "over")


def mutate_cr(rng, data):
    """EM-10 family: literal CR placements - CRLF, lone CR, CR before '<', at the start or
    end of text, next to &#13;, inside attribute values, inside comments and tags."""
    n = len(data)
    piece = rng.choice([b"\r", b"\r\n", b"\r\r\n", b"&#13;\r", b"\r&#13;", b"\r\n\r"])
    kind = rng.randrange(5)
    if kind == 0:                                   # before a '<' (text end / tail)
        lts = [i for i in range(n) if data[i:i + 1] == b"<"]
        if lts:
            i = rng.choice(lts)
            return data[:i] + piece + data[i:], "cr_before_lt"
    if kind == 1:                                   # right after a '>' (text start / tail)
        gts = [i for i in range(n) if data[i:i + 1] == b">"]
        if gts:
            i = rng.choice(gts) + 1
            return data[:i] + piece + data[i:], "cr_after_gt"
    if kind == 2:                                   # inside an attribute value
        qs = [i for i in range(n) if data[i:i + 1] == b'"']
        if qs:
            i = rng.choice(qs) + 1
            return data[:i] + piece + data[i:], "cr_in_attr"
    if kind == 3:                                   # inside a <v>/<f>/<t> text
        for tag in (b"<v>", b"<f>", b"<t>"):
            j = data.find(tag)
            if j >= 0:
                k = j + len(tag) + rng.randint(0, 2)
                return data[:k] + piece + data[k:], "cr_in_text"
    pos = rng.randrange(n + 1) if n else 0          # anywhere (comments, tags, declaration)
    return data[:pos] + piece + data[pos:], "cr_anywhere"


def mutate_bytes(rng, data):
    """One byte-level mutation. Returns (new bytes, name)."""
    n = len(data)
    choice = rng.randrange(8)
    if choice == 7:
        return mutate_cr(rng, data)
    if choice == 6:
        # V3 families: XML-namespace attributes (most) and the whitespace cap (rare: 1 MiB each)
        return mutate_whitespace(rng, data) if rng.random() < 0.01 else mutate_xml_attr(rng, data)
    pos = rng.randrange(n + 1) if n else 0
    if choice == 0:
        return data[:pos] + rng.choice(_BYTES) + data[pos:], "insert_byte"
    if choice == 1 and n:
        k = rng.randint(1, 4)
        return data[:pos] + data[pos + k:], "delete_bytes"
    if choice == 2 and n:
        return data[:pos] + rng.choice(_BYTES) + data[pos + 1:], "replace_byte"
    if choice == 3:
        lts = [i for i in range(n) if data[i:i + 1] == b"<"]
        if lts:
            i = rng.choice(lts)
            return data[:i] + rng.choice(_INSERTS) + data[i:], "insert_markup"
    if choice == 4:
        # namespace tricks: xmlns inside sheetData, unbound prefix, deep nesting
        i = data.find(b"<row")
        if i < 0:
            i = data.find(b"<x:row")
        if i >= 0:
            j = data.find(b">", i)
            extra = rng.choice([b' xmlns:z="urn:z"', b' z:q="1"', b' xmlns=""', b' xmlns:p=""',
                                b' r="1"', b' xmlns:xml="http://www.w3.org/XML/1998/namespace"'])
            if j > 0 and data[j - 1:j] == b"/":
                j -= 1
            return data[:j] + extra + data[j:], "row_attr"
    if choice == 5:
        k = data.rfind(b"</worksheet>")
        if k < 0:
            k = data.rfind(b"</x:worksheet>")
        if k > 0:
            depth = rng.choice([10, 63, 64, 65, 200])
            nest = b"<d>" * depth + b"</d>" * depth
            return data[:k] + nest + data[k:], "deep_nest"
    return data[:pos] + b" " + data[pos:], "insert_space"


def mutants(seed, count):
    """Yields (bytes, description). Each mutant gets one or two mutations."""
    rng = random.Random(seed)
    while count > 0:
        model = gen_clean(rng)
        names = []
        k = rng.choice([1, 2])
        if rng.random() < 0.5:
            for _ in range(k):
                names.append(mutate_model(rng, model))
            data = render(model)
        else:
            data = render(model)
            for _ in range(k):
                data, nm = mutate_bytes(rng, data)
                names.append(nm)
        count -= 1
        yield data, "+".join(names)


# ── harness ──────────────────────────────────────────────────────────────────

def check_clean_generation(classify, scans, seed, count):
    """Positive coverage: every generated clean sheet must be inside G and CLEAN for
    every scan. Returns (n, failures list)."""
    rng = random.Random(seed)
    bad = []
    for i in range(count):
        data = render(gen_clean(rng))
        g = classify(data)
        outs = {name: fn(data) for name, fn in scans.items()}
        if g is not None or any(v is not None for v in outs.values()):
            bad.append((i, g, outs, data[:400]))
    return count, bad


def run_mutation(classify, seed, count, order=None, formula=None, limits=(5, 1)):
    """Validator gate + P-NFC over mutants.

    classify(data) -> None (inside G) | code.  order/formula: native scans with the same
    return convention (optional). Returns a stats dict; stats["violations"] must be empty.
    """
    o_order = oracle("_sheet_order_mismatches")
    o_formula = oracle("_formula_mismatches")
    st = {"mutants": 0, "inside_g": 0, "not_sure": {}, "lxml_rejected": 0,
          "order_clean": 0, "formula_clean": 0, "violations": [], "families": {}}
    for data, desc in mutants(seed, count):
        st["mutants"] += 1
        for fam in desc.split("+"):
            st["families"][fam] = st["families"].get(fam, 0) + 1
        g = classify(data)
        parses = lxml_parses(data)
        if not parses:
            st["lxml_rejected"] += 1
        if g is None:
            st["inside_g"] += 1
            if not parses:
                st["violations"].append(("inside_g_but_lxml_rejects", desc, data))
        else:
            st["not_sure"][g] = st["not_sure"].get(g, 0) + 1
        for name, fn, orc, key in (("order", order, o_order, "order_clean"),
                                   ("formula", formula, o_formula, "formula_clean")):
            if fn is None:
                continue
            res = fn(data)
            if res is not None:
                continue
            st[key] += 1
            if g is not None:
                st["violations"].append((name + "_clean_but_outside_g", desc, data))
            for lim in limits:
                got = run_oracle(orc, scan_zip([data]), lim)
                if got != ("ok", []):
                    st["violations"].append((name + "_false_clean", desc, data, lim, got))
    return st


# ── fixed fixtures (memo 7.1) ─────────────────────────────────────────────────
# Each scan fixture: sheets, limit, expected oracle outcome per scan, and the expected
# native outcome per scan ("CLEAN", "NOT_SURE", or "bypass:<reason>"). Oracle outcome:
# "clean" ([]), "findings" (non-empty list) or an exception type name.

def _row(r, cells=""):
    return '<row r="%s">%s</row>' % (r, cells)


_MALFORMED = sheet("<row r=\"1\"><c r=\"A1\"><v>1</v></c>")[:-20]  # cut inside the root
_SHARED_OK = ('<row r="2"><c r="B2"><f t="shared" ref="B4:B2" si="0">A1+1</f><v>1</v></c></row>'
              '<row r="3"><c r="B3"><f t="shared" si="0"/><v>2</v></c></row>'
              '<row r="4"><c r="B4"><f t="shared" si="0"/><v>3</v></c></row>')
_VALUES = ('<row r="1"><c r="A1"><v>1</v></c><c r="B1" t="s"><v>0</v></c>'
           '<c r="C1" t="inlineStr"><is><t> x </t></is></c>'
           '<c r="D1" t="inlineStr"><is><r><rPr><b/><sz val="11"/></rPr><t>a</t></r>'
           '<r><t>b</t></r></is></c><c r="E1" s="2"/></row>'
           '<row r="3" spans="1:5"><c r="A3"><v>&amp;&lt;&#13;&#x41;</v></c></row>')
_MC_ROOT = ('<worksheet xmlns="%s" xmlns:r="%s" xmlns:mc="%s" mc:Ignorable="x14ac" '
            'xmlns:x14ac="%s">' % (MAIN, REL, MC, X14AC)).encode()
_LONG_NAME = b"<" + b"a" * 60000 + b"/>"


def _sh(body, **kw):
    return sheet(body, **kw)


def scan_fixtures():
    """(id, sheets, limit, {"order": oracle, "formula": oracle}, {"order": native, ...})."""
    C, N = "CLEAN", "NOT_SURE"
    fx = [
        # clean fixtures: CLEAN natively, oracle []
        ("clean_values", [_sh(_VALUES)], 5, ("clean", "clean"), (C, C)),
        ("clean_shared_reversed", [_sh(_SHARED_OK)], 5, ("clean", "clean"), (C, C)),
        ("clean_array", [_sh(_row(5, '<c r="C5"><f t="array" ref="C5:C6">SUM(A1:A2)</f><v>1</v></c>'))],
         5, ("clean", "clean"), (C, C)),
        ("clean_mc_namespaces", [_sh(_row(1, '<c r="A1"><v>1</v></c>'), root_open=_MC_ROOT)], 5,
         ("clean", "clean"), (C, C)),
        ("clean_comments_outside", [_sh(_row(1), before=b"<!-- c -->", after=b"<!--d-->")], 5,
         ("clean", "clean"), (C, C)),
        ("clean_crlf_prolog_epilog", [DECL[:-1] + b"\r\n" + _sh(_row(1))[len(DECL):] + b"\r\n"], 5,
         ("clean", "clean"), (C, C)),
        ("clean_no_sheetdata", [DECL + ROOT_OPEN + b"<dimension ref=\"A1\"/></worksheet>"], 5,
         ("clean", "clean"), (C, C)),
        # R2-02 refusal fixtures
        ("pi_in_sheetdata", [_sh("<?pi x?>" + _row(1))], 5, ("findings", "clean"), (N, N)),
        ("comment_in_sheetdata", [_sh("<!--c-->" + _row(1))], 5, ("clean", "clean"), (N, N)),
        ("row_x_then_malformed", [_sh('<row r="x"/>'), _MALFORMED], 5,
         ("XMLSyntaxError", "XMLSyntaxError"), (N, N)),
        ("ref_third_segment", [_sh(_row(2, '<c r="B2"><f ref="C3:irrelevant:A1">X</f></c>'))], 5,
         ("clean", "clean"), (C, N)),
        ("ref_dollar", [_sh(_row(2, '<c r="B2"><f ref="$A$1">X</f></c>'))], 5,
         ("clean", "clean"), (C, N)),
        ("ref_prefix_match", [_sh(_row(2, '<c r="B2"><f ref="A1suffix">X</f></c>'))], 5,
         ("clean", "findings"), (C, N)),
        ("ref_four_letters", [_sh(_row(2, '<c r="B2"><f ref="AAAA1">X</f></c>'))], 5,
         ("clean", "ValueError"), (C, N)),
        ("comment_in_v", [_sh(_row(1, '<c r="A1"><v>A<!--c-->B</v></c>'))], 5,
         ("clean", "clean"), (N, N)),
        ("cdata_in_v", [_sh(_row(1, '<c r="A1"><v>A<![CDATA[B]]>C</v></c>'))], 5,
         ("clean", "clean"), (N, N)),
        ("comment_in_f", [_sh(_row(1, '<c r="A1"><f t="shared" ref="A1" si="0"><!--c-->A1</f></c>'))],
         5, ("clean", "findings"), (N, N)),  # lxml .text stops at the comment: empty body
        ("cdata_in_f", [_sh(_row(1, '<c r="A1"><f t="shared" ref="A1" si="0"><![CDATA[A1]]></f></c>'))],
         5, ("clean", "clean"), (N, N)),
        ("unbound_prefix", [_sh(_row(1, '<c r="A1" q:x="1"/>'))], 5,
         ("XMLSyntaxError", "XMLSyntaxError"), (N, N)),
        ("lt_in_attribute", [_sh(_row(1, '<c r="A1" s="&lt;"/><c r="B1" s="<"/>'))], 5,
         ("XMLSyntaxError", "XMLSyntaxError"), (N, N)),
        ("double_hyphen_comment", [_sh(_row(1), before=b"<!-- a -- b -->")], 5,
         ("XMLSyntaxError", "XMLSyntaxError"), (N, N)),
        ("cdata_end_in_text", [_sh(_row(1, '<c r="A1"><v>]]></v></c>'))], 5,
         ("XMLSyntaxError", "XMLSyntaxError"), (N, N)),
        ("trailing_garbage_after_diagnostic", [_sh(_row(2) + _row(1)) + b"<"], 5,
         ("XMLSyntaxError", "XMLSyntaxError"), (N, N)),
        # R3-01 counterexamples (standalone)
        ("r3_xml_namespace_bound", [_sh(_row(1), root_open=(
            '<worksheet xmlns="%s" xmlns:p="http://www.w3.org/XML/1998/namespace">' % MAIN).encode())],
         5, ("XMLSyntaxError", "XMLSyntaxError"), (N, N)),
        ("r3_encoded_xmlns_uri", [_sh(_row(1), root_open=(
            '<worksheet xmlns="%s" xmlns:p="http://www.w3.org/2000/xmln&#115;/">' % MAIN).encode())],
         5, ("XMLSyntaxError", "XMLSyntaxError"), (N, N)),
        ("r3_control_char_in_comment", [_sh(_row(1), before=b"<!--a\x01b-->")], 5,
         ("XMLSyntaxError", "XMLSyntaxError"), (N, N)),
        ("r3_long_name", [_sh(_row(1), before=_LONG_NAME)], 5,
         ("XMLSyntaxError", "XMLSyntaxError"), (N, N)),
        ("r3_missing_attr_whitespace", [_sh(_row(1, '<c r="A1"s="1"/>'))], 5,
         ("XMLSyntaxError", "XMLSyntaxError"), (N, N)),
        # CR inside the root (coordinator decision: refused there)
        # EM-10 (memo v5 §14): literal CR in character data / structural whitespace is CLEAN
        ("cr_inside_root", [_sh(_row(1, '<c r="A1"><v>a\r\nb</v></c>'))], 5,
         ("clean", "clean"), (C, C)),
        ("em10_cr_in_v_f_t", [_sh(_row(1, '<c r="A1"><v>\r</v></c><c r="B1"><f>A1\r\n+1</f><v>2</v></c>'
                                         '<c r="C1" t="inlineStr"><is><t>a\rb</t></is></c>'
                                         '<c r="D1" t="inlineStr"><is><r><t>x\r\n</t></r></is></c>'))], 5,
         ("clean", "clean"), (C, C)),
        ("em10_cr_before_lt_and_charref", [_sh(_row(1, '<c r="A1"><v>&#13;\r\n&#13;\r</v></c>'))], 5,
         ("clean", "clean"), (C, C)),
        ("em10_cr_structural_ws", [_sh("\r\n" + _row(1, "\r\n" + '<c r="A1">\r<v>1</v>\r\n</c>' + "\r") + "\r\n")],
         5, ("clean", "clean"), (C, C)),
        ("em10_shared_master_body_cr_only", [_sh(_row(1, '<c r="A1"><f t="shared" ref="A1:A2" si="0">\r\n</f></c>')
                                                + _row(2, '<c r="A2"><f t="shared" si="0"/></c>'))], 5,
         ("clean", "findings"), (C, N)),
        ("em10_shared_master_body_visible_with_cr", [_sh(_row(1, '<c r="A1"><f t="shared" ref="A1:A2" si="0">\r\nA1\r</f></c>')
                                                        + _row(2, '<c r="A2"><f t="shared" si="0"/></c>'))], 5,
         ("clean", "clean"), (C, C)),
        ("em10_cr_in_attribute_refused", [_sh(_row(1, '<c r="A1" s="1\r"><v>1</v></c>'))], 5,
         ("clean", "clean"), (N, N)),
        ("em10_cr_in_comment_refused", [_sh(_row(1), before=b"<!--a\r\nb-->")], 5,
         ("clean", "clean"), (N, N)),
        # other N2/N3 cases (NOT_SURE -> oracle)
        ("findings_then_malformed", [_sh(_row(2) + _row(1)), _MALFORMED], 5,
         ("XMLSyntaxError", "XMLSyntaxError"), (N, N)),
        ("findings_then_malformed_limit1", [_sh(_row(2) + _row(1)), _MALFORMED], 1,
         ("findings", "XMLSyntaxError"), (N, N)),
        ("malformed_then_findings", [_MALFORMED, _sh(_row(2) + _row(1))], 5,
         ("XMLSyntaxError", "XMLSyntaxError"), (N, N)),
        ("missing_master", [_sh(_row(1, '<c r="A1"><f t="shared" si="0"/></c>'))], 5,
         ("clean", "findings"), (C, N)),
        ("two_masters", [_sh(_row(1, '<c r="A1"><f t="shared" ref="A1:B1" si="0">X</f></c>'
                                 '<c r="B1"><f t="shared" ref="B1" si="0">Y</f></c>'))], 5,
         ("clean", "findings"), (C, N)),
        ("empty_master_body", [_sh(_row(1, '<c r="A1"><f t="shared" ref="A1" si="0"> </f></c>'))], 5,
         ("clean", "findings"), (C, N)),
        ("si_missing", [_sh(_row(1, '<c r="A1"><f t="shared" ref="A1">X</f></c>'))], 5,
         ("clean", "clean"), (C, N)),
        ("si_empty", [_sh(_row(1, '<c r="A1"><f t="shared" ref="A1" si="">X</f></c>'))], 5,
         ("clean", "clean"), (C, N)),
        ("nonshared_ref_excludes_own", [_sh(_row(1, '<c r="A1"><f ref="B1:B2">X</f></c>'))], 5,
         ("clean", "findings"), (C, N)),
        # nonpositive limits (R3-04): bypass, oracle stop points
        ("limit0_clean_shared_first", [_sh(_SHARED_OK), _MALFORMED], 0,
         ("clean", "clean"),  # both oracles stop after sheet 1 at limit 0
         ("bypass:limit_nonpositive", "bypass:limit_nonpositive")),
        ("limit0_invalid_row_first", [_sh('<row r="x"/>'), _MALFORMED], 0,
         ("XMLSyntaxError", "XMLSyntaxError"),
         ("bypass:limit_nonpositive", "bypass:limit_nonpositive")),
        ("limit_minus1_clean", [_sh(_VALUES)], -1, ("clean", "clean"),
         ("bypass:limit_nonpositive", "bypass:limit_nonpositive")),
        # V3-01: XML-namespace attributes (reviewer reproducers first)
        ("v3_xml_id_invalid", [V3_INVALID_ID], 5, ("XMLSyntaxError", "XMLSyntaxError"), (N, N)),
        ("v3_xml_id_duplicate", [V3_DUPLICATE_ID], 5, ("XMLSyntaxError", "XMLSyntaxError"), (N, N)),
        ("v3_xml_id_invalid_later_sheet", [_sh(_VALUES), V3_INVALID_ID], 5,
         ("XMLSyntaxError", "XMLSyntaxError"), (N, N)),
        ("v3_xml_id_valid", [_V3_PREFIX + b'<row r="1" xml:id="ok"/>' + _V3_SUFFIX], 5,
         ("clean", "clean"), (N, N)),
        # v238: 우리가 앞뒤 공백 글자에 쓰는 xml:space="preserve" 는 셀 글자 요소에서만 G 안이다
        ("v3_xml_space_inline", [_sh('<row r="1"><c r="A1" t="inlineStr"><is><t xml:space="preserve">'
                                     ' x </t></is></c></row>')], 5, ("clean", "clean"), (C, C)),
        ("v238_xml_space_f_v", [_sh('<row r="1"><c r="A1" t="str"><f xml:space="preserve"> B1</f>'
                                    '<v xml:space="preserve"> x</v></c></row>')], 5, ("clean", "clean"), (C, C)),
        ("v238_xml_space_default", [_sh('<row r="1"><c r="A1" t="inlineStr"><is><t xml:space="default">'
                                        ' x </t></is></c></row>')], 5, ("clean", "clean"), (N, N)),
        ("v238_xml_space_on_cell", [_sh('<row r="1"><c r="A1" xml:space="preserve"/></row>')], 5,
         ("clean", "clean"), (N, N)),
        ("v3_xml_lang_root", [_sh(_row(1), root_open=('<worksheet xmlns="%s" xml:lang="ko">' % MAIN).encode())],
         5, ("clean", "clean"), (N, N)),
        # V3-02: structural whitespace cap (exact boundary vs one over) and S5 run-property text
        ("v3_ws_cap_sheetdata_direct", [_sh(" " * (1 << 20))], 5, ("clean", "clean"), (C, C)),
        ("v3_ws_over_sheetdata_direct", [_sh(" " * ((1 << 20) + 1))], 5, ("clean", "clean"), (N, N)),
        ("v3_ws_cap_child_tail", [_sh(_row(1) + " " * (1 << 20))], 5, ("clean", "clean"), (C, C)),
        ("v3_ws_over_child_tail", [_sh(_row(1) + " " * ((1 << 20) + 1))], 5, ("clean", "clean"), (N, N)),
        ("v3_ws_over_in_cell", [_sh(_row(1, '<c r="A1">' + " " * ((1 << 20) + 1) + '<v>1</v></c>'))], 5,
         ("clean", "clean"), (N, N)),
        ("v3_rpr_text", [_sh(_row(1, '<c r="A1" t="inlineStr"><is><r><rPr><b> </b></rPr><t>x</t></r>'
                                     '</is></c>'))], 5, ("clean", "clean"), (N, N)),
    ]
    return fx


def r301_counterexample_sheets():
    """The R3-01 counterexamples as whole worksheets (for the untouched-later-sheet tests)."""
    return {k: s[0] for k, s, *_ in scan_fixtures() if k.startswith("r3_")}


# V3-01 reviewer reproducers (exact bytes: no BOM, declaration or trailing newline).
_V3_PREFIX = b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
_V3_SUFFIX = b'</sheetData></worksheet>'
V3_INVALID_ID = _V3_PREFIX + b'<row r="1" xml:id="2"/>' + _V3_SUFFIX
V3_DUPLICATE_ID = _V3_PREFIX + b'<row r="1" xml:id="dup"/><row r="2" xml:id="dup"/>' + _V3_SUFFIX


def v3_counterexample_sheets():
    """Sheets the oracle rejects that grammar G accepted before the V3 fix."""
    return {"v3_xml_id_invalid": V3_INVALID_ID, "v3_xml_id_duplicate": V3_DUPLICATE_ID}


# V3-02 reproducers: the oracle ACCEPTS these (no finding, no exception); native refuses.
V3_WS_OVER = (_V3_PREFIX + b" " * ((1 << 20) + 1) + _V3_SUFFIX)
V3_RPR_TEXT = (_V3_PREFIX + b'<row r="1"><c r="A1" t="inlineStr"><is><r><rPr><b> </b></rPr><t>x</t>'
               b'</r></is></c></row>' + _V3_SUFFIX)


def v3_oracle_accepted_sheets():
    return {"v3_ws_over": V3_WS_OVER, "v3_rpr_text": V3_RPR_TEXT}



# ── v237 소스 칸 읽기(고정 사본) ─────────────────────────────────────────────
# v238 이 서식 번호 읽기와 값 종류 읽기를 한 번으로 합쳤다. 아래는 합치기 전 코드 그대로이고,
# 합친 읽기(파이썬 · 네이티브)가 이것과 같은지 대조한다.

def v237_cell_styles(src_zip, sheet_name):
    from excelmerge import xlsx_writer as xw
    sheet_path = xw._resolve_sheet_path(src_zip, sheet_name)
    if sheet_path not in src_zip.namelist():
        return {}
    root = etree.fromstring(src_zip.read(sheet_path))
    sd = root.find("{%s}sheetData" % MAIN)
    out = {}
    if sd is not None:
        for row_el in sd:
            for c_el in row_el:
                ref = c_el.get("r")
                s = c_el.get("s")
                if ref and s is not None:
                    try:
                        out[ref] = int(s)
                    except ValueError:
                        pass
    return out


def v237_cell_kind(c_el):
    t = c_el.get("t") or "n"
    v_el = c_el.find("{%s}v" % MAIN)
    raw = v_el.text if v_el is not None else None
    if c_el.find("{%s}f" % MAIN) is not None:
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


def v237_cell_kinds(src_zip, sheet_name, refs, styles_out=None):
    from excelmerge import xlsx_writer as xw
    wanted = refs if isinstance(refs, (set, frozenset)) else set(refs)
    if not wanted:
        return {}
    sheet_path = xw._resolve_sheet_path(src_zip, sheet_name)
    if sheet_path not in src_zip.namelist():
        return {}
    sd = etree.fromstring(src_zip.read(sheet_path)).find("{%s}sheetData" % MAIN)
    out = {}
    if sd is not None:
        for row_el in sd:
            for c_el in row_el:
                ref = c_el.get("r")
                if ref and ref in wanted:
                    kind = v237_cell_kind(c_el)
                    if kind is None:
                        out.pop(ref, None)
                    else:
                        out[ref] = kind
                        if styles_out is not None and kind[0] == "n":
                            try:
                                styles_out[ref] = int(c_el.get("s") or 0)
                            except ValueError:
                                pass
    return out


def v237_source_cells(src_zip, sheet_name, refs):
    """(서식 번호, 값 종류, 숫자 칸의 서식 번호) — v237 의 두 읽기를 이어 부른 결과."""
    styles = {r: s for r, s in v237_cell_styles(src_zip, sheet_name).items() if r in refs}
    nums = {}
    kinds = v237_cell_kinds(src_zip, sheet_name, refs, nums)
    return styles, kinds, nums


# ── native / scope access for the tests ──────────────────────────────────────

def native_s1():
    """excelmerge._native when it carries the S1 functions, else None."""
    try:
        from excelmerge import _native
    except Exception:  # noqa: BLE001 - absent or unloadable module
        return None
    if not all(hasattr(_native, n) for n in ("g_classify", "order_scan", "formula_scan",
                                              "promote_scan", "cell_facts")):
        return None
    return _native


def need_native():
    """The S1 module, or skip (modes off/auto) / fail (modes 1/strict) when absent (memo 7.1)."""
    import os
    import pytest
    m = native_s1()
    if m is None:
        if os.environ.get("EXCELMERGE_NATIVE") in ("1", "strict"):
            pytest.fail("native S1 module required in EXCELMERGE_NATIVE=%s but not built"
                        % os.environ.get("EXCELMERGE_NATIVE"))
        pytest.skip("native S1 module not built")
    return m


def need_scope():
    """excelmerge.native with the scope object (step 2), or skip."""
    import pytest
    from excelmerge import native
    if not hasattr(native, "Scope"):
        pytest.skip("excelmerge.native has no Scope yet")
    return native


def need_ports():
    """The S1 wrappers in xlsx_writer (the *_py oracles exist once they are in), or skip."""
    import pytest
    from excelmerge import xlsx_writer as xw
    native = need_scope()
    if not all(hasattr(xw, n + "_py") for n in ("_sheet_order_mismatches", "_formula_mismatches",
                                                 "_promote_empty_cols_to_delete")):
        pytest.skip("S1 wrappers not in xlsx_writer yet")
    return native


def scope_in(monkeypatch, mode, label="test"):
    """A fresh scope created under EXCELMERGE_NATIVE=mode ('' = unset = auto); the mode is
    read once, when the scope is created (memo 2.1)."""
    native = need_ports()
    if mode == "":
        monkeypatch.delenv("EXCELMERGE_NATIVE", raising=False)
    else:
        monkeypatch.setenv("EXCELMERGE_NATIVE", mode)
    return native.Scope(label)


ZERO = {"attempts": 0, "completions": 0, "refused": {}, "unavailable": 0, "stale": 0,
        "incompatible": 0, "error": {}, "bypass": {}}


def counts(scope, op):
    """Counters of one operation in a scope (all-zero when never touched)."""
    c = dict(ZERO)
    c.update(scope.counters().get(op, {}))
    return c


def assert_exact(scope, op, expected):
    """Gate rule 1 + 2 on a supported fixture: completions = attempts = expected > 0 and
    no refusal, unavailable, stale, incompatible or error."""
    c = counts(scope, op)
    assert expected > 0
    assert c["attempts"] == expected and c["completions"] == expected, (op, c)
    assert not c["refused"] and not c["error"], (op, c)
    assert c["unavailable"] == c["stale"] == c["incompatible"] == 0, (op, c)


def same_outcome(fn_a, fn_b):
    """Run two zero-argument callables; compare result or exception type and text."""
    def run(fn):
        try:
            return ("ok", fn())
        except Exception as e:  # noqa: BLE001
            return ("raise", type(e).__name__, str(e))
    return run(fn_a), run(fn_b)


# ── real save paths (two-way worker, three-way writer) ────────────────────────

def xlsx(path, sheets):
    """openpyxl workbook: sheets = {name: rows}. Returns the path."""
    import openpyxl
    wb = openpyxl.Workbook()
    first = True
    for name, rows in sheets.items():
        ws = wb.active if first else wb.create_sheet(name)
        ws.title = name
        first = False
        for r in rows:
            ws.append(r)
    wb.save(str(path))
    return str(path)


def add_member(path, name, data):
    """Rewrites the zip with one more member (for example an untouched later worksheet)."""
    with zipfile.ZipFile(path) as z:
        members = [(i, z.read(i.filename)) for i in z.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for info, d in members:
            z.writestr(info, d)
        z.writestr(name, data)


def run_two_way(path_a, path_b, sheet=None):
    """StagedMergeWorker.run (A -> B, every stageable cell), synchronously.
    Returns (done list, error list)."""
    from excelmerge.constants import DIR_A2B
    from excelmerge.diff_engine import compute_diff, match_columns, usable_col_meta
    from excelmerge.loaders import clear_values_cache, load_values_any
    from excelmerge.staging import stageable_cells
    from excelmerge.workers import StagedMergeWorker
    clear_values_cache()
    a = load_values_any(path_a, sheet_name=sheet)
    clear_values_cache()
    b = load_values_any(path_b, sheet_name=sheet)
    col_meta = usable_col_meta(match_columns(a, b, 0), 0)
    matrix, row_meta = compute_diff(a, b, key_col=0, key_row=0, col_meta=col_meta)
    cells = stageable_cells(matrix, [(r, c) for r in range(len(matrix))
                                     for c in range(len(matrix[r]))])
    staged = {rc: DIR_A2B for rc in cells}
    w = StagedMergeWorker(None, path_b, matrix, row_meta, staged, sheet_name=sheet,
                          src_path=path_a, src_sheet_name=sheet, col_meta=col_meta)
    done, err = [], []
    w.done.connect(done.append)
    w.error.connect(err.append)
    w.run()
    return done, err


def three_way_inputs(l, b, r, sheet_names):
    """[(name, matrix, row_meta, col_meta, decisions)] for write_merge3."""
    from excelmerge.diff3_engine import auto_merge_plan, compute_diff3, match_columns3
    from excelmerge.loaders import clear_values_cache, load_values_any
    out = []
    for name in sheet_names:
        data = []
        for p in (l, b, r):
            clear_values_cache()
            data.append(load_values_any(p, None, name))
        cm = match_columns3(*data, 0)
        m, meta = compute_diff3(*data, 0, 0, cm)
        out.append((name, m, meta, cm, auto_merge_plan(m)))
    return out


def is_test_build(m):
    try:
        return m.build_identity().get("variant") in ("test", "test-hooks")
    except Exception:  # noqa: BLE001
        return False


def need_test_build():
    import pytest
    m = need_native()
    if not is_test_build(m):
        pytest.skip("fault hook only in the test-hooks build")
    return m


def need_plumbing():
    """Scope plumbing through _write_patches_to_file and the workers (step 2), or skip."""
    import inspect
    import pytest
    from excelmerge import xlsx_writer as xw
    native = need_ports()
    if "native_scope" not in inspect.signature(xw._write_patches_to_file).parameters:
        pytest.skip("scope plumbing not in the writer yet")
    return native


def leftovers(folder):
    import os
    return sorted(n for n in os.listdir(folder)
                  if n.endswith(".tmp_merge") or ".em3_" in n or n.endswith(".bak"))
