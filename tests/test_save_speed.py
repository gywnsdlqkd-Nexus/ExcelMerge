import pytest

from excelmerge import xlsx_writer as writer


def test_expected_width_after_edits_and_row_deletion():
    before = [["old"], [], ["deleted", "tail"]]
    result = writer._expected_after(
        before, {"D1": "remove", "B2": "=A1"}, [[(3, "insert")]],
        {3}, ["XFD", "D"],
    )
    assert result == [["old", "", "", ""], ["", "=A1"], ["", "", "", "insert"]]
    assert before == [["old"], [], ["deleted", "tail"]]


def test_expected_empty_grid_checks_every_column():
    with pytest.raises(ValueError, match="invalid!"):
        writer._expected_after([], {}, delete_col_letters=iter(["ZZZ", "invalid!"]))


def test_patch_duplicate_reference_uses_last_cell_even_in_another_row():
    xml = (f'<worksheet xmlns="{writer._NS}"><sheetData><row r="1">'
           '<c r="A1"><v>1</v></c></row><row r="2"><c r="A1"><v>2</v></c>'
           '</row></sheetData></worksheet>').encode()
    tree = writer.etree.fromstring(writer._patch_sheet_xml(xml, {"A1": "3"}))
    assert [v.text for v in tree.iter(writer._TAG_V)] == ["1", "3"]


def test_shared_formula_scope_and_first_formula_per_cell():
    data = writer.etree.fromstring(
        (f'<sheetData xmlns="{writer._NS}"><row r="1"><c r="A1"><f>1</f>'
         '<f t="shared" si="later"/></c><c r="B1"><ext><f t="shared" si="nested"/>'
         '</ext></c><odd r="C1"><f t="shared" si="" ref="C1">1</f></odd>'
         '<c r="D1"><f t="shared"/></c><c r="E1"><f t="shared" si="0"/>'
         '</c></row></sheetData>').encode()
    )
    groups = writer._shared_groups(data)
    assert list(groups) == ["", "0"]
    assert groups[""]["origin"] == "C1"
    assert groups["0"]["cells"][0][1] == "E1"
