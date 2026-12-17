# -*- coding: utf-8 -*-
"""Grammar G validator alone (design memo v4 section 3.2, step 3).

Validator gate: every fixed fixture and every mutant the validator calls "inside G" must
parse in lxml, every listed counterexample must be NOT_SURE, and no scan may answer CLEAN
where the Python oracle would report or raise (P-NFC). Synthetic data only.

The oracle checks run without the native module (mode 0 baseline); the native checks
need the S1 module and skip in auto/off when it is absent (fail in 1/strict).
"""
import pytest

import native_s1_support as S

FIXTURES = S.scan_fixtures()
IDS = [f[0] for f in FIXTURES]
MUTANTS = 100_000          # memo 7.1: at least 100,000 mutants per run
SEED = 20261211


def _oracle_kind(name, sheets, limit):
    kind, val = S.run_oracle(S.oracle(name), S.scan_zip(sheets), limit)
    if kind == "raise":
        return val
    return "clean" if val == [] else "findings"


@pytest.mark.parametrize("fx", FIXTURES, ids=IDS)
def test_fixture_oracle_outcomes(fx, monkeypatch):
    """Every fixture's stated oracle outcome is what the Python oracle does today."""
    monkeypatch.setenv("EXCELMERGE_NATIVE", "0")
    fid, sheets, limit, exp_oracle, _exp_native = fx
    assert _oracle_kind("_sheet_order_mismatches", sheets, limit) == exp_oracle[0]
    assert _oracle_kind("_formula_mismatches", sheets, limit) == exp_oracle[1]


@pytest.mark.parametrize("fx", FIXTURES, ids=IDS)
def test_fixture_clean_sheets_parse_in_lxml(fx):
    """A fixture expected CLEAN for a scan must parse in lxml (G is a subset of lxml)."""
    fid, sheets, _limit, _o, exp_native = fx
    if "CLEAN" in exp_native:
        assert all(S.lxml_parses(s) for s in sheets), fid


@pytest.mark.parametrize("fx", FIXTURES, ids=IDS)
def test_fixture_native_classification(fx):
    m = S.need_native()
    fid, sheets, _limit, _o, exp_native = fx
    for fn, exp in ((m.order_scan, exp_native[0]), (m.formula_scan, exp_native[1])):
        if exp.startswith("bypass:"):
            continue
        codes = [fn(s) for s in sheets]
        if exp == "CLEAN":
            assert codes == [None] * len(sheets), (fid, codes)
            assert all(m.g_classify(s) is None for s in sheets)
        else:
            assert any(c is not None for c in codes), (fid, codes)


def test_r301_counterexamples_are_not_sure():
    m = S.need_native()
    sheets = S.r301_counterexample_sheets()
    assert len(sheets) == 5
    for name, data in sheets.items():
        assert not S.lxml_parses(data), name
        assert m.g_classify(data) is not None, name
        assert m.order_scan(data) is not None and m.formula_scan(data) is not None, name


@pytest.mark.parametrize("data, code", [
    (b'<?xml version="1.0"?>\r\n<a/>\r\n', None),                 # prolog/epilog CR allowed
    (b"<a>\r\n</a>", None),                                        # EM-10: CR in character data
    (b"<a>x\ry\r\n<b/>\r</a>", None),
    (b"<a>&#13;\r\n&#13;</a>", None),
    (b"<a\r\nb='1'/>", "W4.attr_ws"),                              # CR in tag whitespace stays refused
    (b"<a b='\r'/>", "W0.cr"),
    (b"<a><!--\r--></a>", "W0.cr"),
    (b"\xef\xbb\xbf<a/>", "W0.bom"),
    (b"<a>\x01</a>", "W0.char"),
    (b'<w xmlns:p="urn:a]]>b"/>', "W6.uri_chars"),                # found by the mutants
    (b'<w xmlns:p=" urn:a"/>', "W6.uri_chars"),
    (b'<w xmlns:p="-ttp://a/b"/>', "W6.uri_chars"),
    (b'<w xmlns:p="http://a.or:/b"/>', "W6.uri_chars"),
    (b'<w xmlns:p=""/>', "W6.empty_decl"),
    (b'<w xmlns:xml="http://www.w3.org/XML/1998/namespace"/>', "W6.reserved_prefix"),
    (b"<a>&#123456789;</a>", "W7.ref_digits"),
    (b"<a>&#xFFFE;</a>", "W7.ref_char"),
    # V3-01 / V3-02
    (S.V3_INVALID_ID, "W6.xml_attr"),
    (S.V3_DUPLICATE_ID, "W6.xml_attr"),
    (b'<w xml:lang="ko"/>', "W6.xml_attr"),
    (b'<w><t xml:space="preserve"> </t></w>', "W6.xml_attr"),
    # 이름을 붙인다 — 1 MB 데이터가 그대로 시험 이름이 되면 pytest 가 PYTEST_CURRENT_TEST 에
    # 넣다가 Windows 환경변수 한도(32,767자)에 걸린다.
    pytest.param(S.sheet(" " * (1 << 20)), None, id="text_len-at-cap"),
    pytest.param(S.sheet(" " * ((1 << 20) + 1)), "W8.text_len", id="text_len-over-cap"),
    pytest.param(S.sheet('<row r="1"/>' + "\n" * ((1 << 20) + 1)), "W8.text_len",
                 id="text_len-over-cap-after-row"),
    (S.sheet('<row r="1"><c r="A1" t="inlineStr"><is><r><rPr><b> </b></rPr><t>x</t></r></is></c></row>'),
     "S5.rpr_text"),
])
def test_rule_codes(data, code):
    m = S.need_native()
    assert m.g_classify(data) == code
    if code is None:
        assert S.lxml_parses(data)


def test_positive_coverage_generated_clean_sheets():
    """Every generated clean sheet is inside G and CLEAN for both scans (memo 7.1)."""
    m = S.need_native()
    n, bad = S.check_clean_generation(
        m.g_classify, {"order": m.order_scan, "formula": m.formula_scan}, SEED, 3000)
    assert n == 3000 and bad == [], bad[:3]


def test_validator_gate_and_p_nfc_on_mutants():
    """>= 100,000 mutants: inside G => lxml parses; scan CLEAN => oracle [] (limits 5, 1)."""
    m = S.need_native()
    st = S.run_mutation(m.g_classify, SEED, MUTANTS, order=m.order_scan,
                        formula=m.formula_scan)
    print("mutation stats:", {k: v for k, v in st.items() if k != "violations"})
    assert st["mutants"] == MUTANTS
    assert st["violations"] == [], st["violations"][:3]
    # both classes must be exercised, or the run proves nothing
    assert st["inside_g"] > 1000 and st["lxml_rejected"] > 1000
    assert st["order_clean"] > 1000 and st["formula_clean"] > 1000
    # V3 families are exercised (XML-namespace attributes; whitespace cap and S5 text)
    fam = st["families"]
    assert fam.get("xml_attr", 0) > 1000, fam
    assert fam.get("ws_cap", 0) + fam.get("ws_over", 0) + fam.get("rpr_text", 0) > 20, fam
    # EM-10 CR placements are exercised
    assert sum(v for k, v in fam.items() if k.startswith("cr_")) > 5000, fam
